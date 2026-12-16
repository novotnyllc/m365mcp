import { createHmac } from "node:crypto";
import type { Config } from "../config.ts";
import { open, seal } from "../crypto/envelope.ts";
import { random } from "../crypto/pkce.ts";
import type { Context, Direct } from "../dispatch.ts";
import { HttpError } from "../http/request.ts";
import { Denied, now, Unavailable, type Change, type Document, type Metadata, type Store } from "./types.ts";

const day = 86400;
const indexLifetime = 91 * day; // Beyond the grant's idle deadline. Renew on grant rotation.
const partition = (grant: string) => "actions:" + grant;
const indexId = "index";
const maxBindings = 256;
type Outcome = "accepted" | "completed" | "unknown";
interface Binding {
  effect: string;
  exact: string;
  created: number;
  status: Outcome;
  duplicate?: boolean;
}
interface Index {
  key: string;
  requests: Record<string, Binding>;
}

// Action documents share the existing TTL-enabled store. The grant fields of
// the storage envelope stay empty. Identity and effect are only in ciphertext.
function document(pk: string, id: string, ttl: number): Document {
  if (ttl <= 0) throw new Denied();
  return {
    pk, id, type: "action", status: "active", tid: "", oid: "", client_id: "", preset: "", scopes: [],
    created_at: now(), last_used_at: now(), idle_expiry: now() + ttl, ttl,
  };
}
function write(doc: Document, prior?: Document): Change {
  if (!prior) return { kind: "create", id: doc.id, doc };
  if (!prior._etag) throw new Unavailable();
  return { kind: "replace", id: doc.id, doc, etag: prior._etag };
}
function mac(index: Index, purpose: string, data: unknown) {
  return createHmac("sha256", Buffer.from(index.key, "base64url"))
    .update(JSON.stringify(["action-v1", purpose, data]))
    .digest("base64url");
}
function effect(index: Index, input: Direct) {
  // The reviewed argument contracts contain only string primitives. Canonicalize
  // the recipient for duplicate checks, preserving exactly what will be sent.
  const args = Object.keys(input.arguments).sort().map(name => {
    const value = String(input.arguments[name]).normalize("NFC");
    return [name, name === "to" ? value.toLowerCase() : value];
  });
  return mac(index, "effect", [input.operation, args]);
}
function report(binding: Binding) {
  if (binding.status === "unknown") return {
    status: "unknown",
    message: "A matching change may already have run. Do not repeat it. Check Microsoft 365 directly.",
  };
  return binding.status === "accepted"
    ? { status: "accepted", message: "Accepted by Graph. Delivery is not guaranteed." }
    : { status: "completed" };
}

// One encrypted index and ETag per grant serialize request and effect claims.
// The separate random HMAC key survives envelope-key rotation.
export class Actions {
  private config: Config;
  private db: Store;
  constructor(config: Config, db: Store) {
    this.config = config;
    this.db = db;
  }
  private unpack<T>(doc: Document): T {
    if (doc.type !== "action" || doc.status !== "active" || !doc.box || doc.idle_expiry <= now())
      throw new Denied();
    return open<T>(this.config, doc, Buffer.alloc(32), doc.box);
  }
  private pack(doc: Document, value: unknown, prior?: Document) {
    doc.box = seal(this.config, doc, Buffer.alloc(32), value);
    return write(doc, prior);
  }
  async execute(context: Context, input: Direct, send: () => Promise<void>) {
    const pk = partition(context.session.pk);
    for (let attempt = 0; attempt < 5; attempt++) {
      const doc = await this.db.read(pk, indexId);
      const index: Index = doc ? this.unpack<Index>(doc) : { key: random(), requests: {} };
      const { requests } = index;
      const id = mac(index, "request", input.requestId);
      const key = effect(index, input);
      const exact = mac(index, "exact", [input.operation, input.revision, input.arguments]);
      const previous = requests[id];
      if (previous) {
        if (previous.exact !== exact) throw new HttpError(400);
        return report(previous);
      }
      for (const [otherId, other] of Object.entries(requests)) {
        if (other.created + day <= now() && (other.status !== "unknown" || other.duplicate))
          delete requests[otherId];
      }
      if (Object.keys(requests).length >= maxBindings) throw new HttpError(429);
      const duplicate = Object.values(requests).some(other => !other.duplicate && other.effect === key);
      const claim: Binding = { effect: key, exact, created: now(), status: "unknown", duplicate };
      requests[id] = claim;
      await context.fresh();
      const change = this.pack(document(pk, indexId, indexLifetime), index, doc);
      if (!(await this.db.batch(pk, [change]))) continue;
      if (duplicate) return report(claim);
      // A lost acknowledgment or crash leaves the guard in force for the grant lifetime.
      try {
        await send();
        return await this.complete(pk, id, exact, input.operation === "send-mail" ? "accepted" : "completed");
      } catch {
        return report(claim);
      }
    }
    throw new Unavailable();
  }
  private async complete(pk: string, id: string, exact: string, status: Outcome) {
    for (let attempt = 0; attempt < 5; attempt++) {
      const doc = await this.db.read(pk, indexId);
      if (!doc) throw new Denied();
      const index = this.unpack<Index>(doc);
      const binding = index.requests[id];
      if (!binding || binding.exact !== exact || binding.duplicate || binding.status !== "unknown")
        throw new Denied();
      binding.status = status;
      binding.created = now();
      if (await this.db.batch(pk, [this.pack(document(pk, indexId, indexLifetime), index, doc)]))
        return report(binding);
    }
    throw new Unavailable();
  }
  async renew(grant: Metadata) {
    const pk = partition(grant.pk);
    const doc = await this.db.read(pk, indexId);
    if (!doc) return;
    const index = this.unpack<Index>(doc);
    // Do not extend the grant beyond an unresolved guard on a stale read.
    if (!(await this.db.batch(pk, [this.pack(document(pk, indexId, indexLifetime), index, doc)])))
      throw new Unavailable();
  }
}

// This also runs from CLI revocation, which has no master keys. Seal off
// creators first, then purge any legacy rows in bounded batches.
export async function purgeActions(db: Store, grant: Metadata) {
  if (!grant.preset.startsWith("p2.")) return;
  const pk = partition(grant.pk);
  for (let attempt = 0; attempt < 6; attempt++) {
    const prior = await db.read(pk, indexId);
    const ids = (await db.children(pk)).filter(id => id !== indexId);
    const changes: Change[] = ids.slice(0, 99).map(id => ({ kind: "delete", id }));
    if (prior?.status !== "revoked") {
      const marker = document(pk, indexId, 600);
      marker.status = "revoked";
      changes.unshift(write(marker, prior));
    }
    if (!changes.length || (await db.batch(pk, changes) && ids.length <= 99)) return;
  }
  throw new Unavailable();
}
