import { createHmac } from "node:crypto";
import type { Config } from "../config.ts";
import { open, seal } from "../crypto/envelope.ts";
import { random } from "../crypto/pkce.ts";
import type { Context, Direct } from "../dispatch.ts";
import { HttpError } from "../http/request.ts";
import { GraphThrottle } from "../listener.ts";
import { Denied, now, Unavailable, type Change, type Document, type Metadata, type Store } from "./types.ts";

const day = 86400;
const indexLifetime = 91 * day; // Beyond the grant's idle deadline. Renew on grant rotation.
const partition = (grant: string) => "actions:" + grant;
const indexId = "index";
const maxEffects = 256;
const maxReceipts = 128; // Each of 64 HMAC prefixes has a separate encrypted document.
const receiptLifetime = 120 * day;
type Outcome = "accepted" | "completed" | "unknown" | "notSent" | "suppressed" | "rejected";
interface Binding {
  exact: string;
  status: Outcome;
}
type Receipts = Record<string, Binding>;
interface Page { doc?: Document; requests: Receipts }
interface Index {
  key: string;
  guards: Record<string, number>; // Zero while the outcome is uncertain, otherwise expiry.
  buckets: Record<string, number>;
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
  if (binding.status === "suppressed") return {
    status: "suppressed",
    message: "This request did not dispatch. Check the original request's outcome. Do not repeat the change.",
  };
  if (binding.status === "rejected") return {
    status: "rejected",
    message: "Graph rejected this change due to throttling. No automatic retry. Wait before submitting a new request.",
  };
  if (binding.status === "notSent") return { status: "notSent", message: "Dispatch did not start." };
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
  private async receipts(pk: string, index: Index, bucket: string): Promise<Page> {
    const doc = await this.db.read(pk, bucket);
    if (!doc && index.buckets[bucket]) throw new Unavailable();
    return { doc, requests: doc ? this.unpack<Receipts>(doc) : {} };
  }
  private save(doc: Document | undefined, pk: string, index: Index, bucket: string, receipts: Page) {
    const page = document(pk, bucket, receiptLifetime);
    index.buckets[bucket] = page.idle_expiry;
    return this.db.batch(pk, [
      this.pack(document(pk, indexId, indexLifetime), index, doc),
      this.pack(page, receipts.requests, receipts.doc),
    ]);
  }
  async execute(context: Context, input: Direct, prepare: () => Promise<() => Promise<void>>) {
    const pk = partition(context.session.pk);
    for (let attempt = 0; attempt < 5; attempt++) {
      const doc = await this.db.read(pk, indexId);
      const index: Index = doc ? this.unpack<Index>(doc) : { key: random(), guards: {}, buckets: {} };
      const id = mac(index, "request", input.requestId);
      const bucket = id[0]!;
      const receipts = await this.receipts(pk, index, bucket);
      const key = effect(index, input);
      const exact = mac(index, "exact", [input.operation, input.revision, input.arguments]);
      const previous = receipts.requests[id];
      if (previous) {
        if (previous.exact !== exact) throw new HttpError(400);
        return report(previous);
      }
      for (const [effectId, expires] of Object.entries(index.guards))
        if (expires && expires <= now()) delete index.guards[effectId];
      const duplicate = Object.hasOwn(index.guards, key);
      if (Object.keys(receipts.requests).length >= maxReceipts ||
          (!duplicate && Object.keys(index.guards).length >= maxEffects)) throw new HttpError(429);
      const claim: Binding = { exact, status: duplicate ? "suppressed" : "unknown" };
      receipts.requests[id] = claim;
      if (!duplicate) index.guards[key] = 0;
      await context.fresh();
      if (!(await this.save(doc, pk, index, bucket, receipts))) continue;
      if (duplicate) return report(claim);
      // Only a failed pre-dispatch check can release a claim without a listener response.
      let status: Outcome = "notSent";
      try {
        const send = await prepare();
        context.signal.throwIfAborted();
        status = "unknown";
        await send();
        status = input.operation === "send-mail" ? "accepted" : "completed";
      } catch (error) {
        if (status === "unknown") {
          if (!(error instanceof GraphThrottle)) return report(claim);
          status = "rejected";
        }
      }
      try {
        return await this.complete(pk, id, key, exact, status);
      } catch {
        return report(claim);
      }
    }
    throw new Unavailable();
  }
  private async complete(pk: string, id: string, key: string, exact: string, status: Outcome) {
    for (let attempt = 0; attempt < 5; attempt++) {
      const doc = await this.db.read(pk, indexId);
      if (!doc) throw new Denied();
      const index = this.unpack<Index>(doc);
      const bucket = id[0]!;
      const receipts = await this.receipts(pk, index, bucket);
      const binding = receipts.requests[id];
      if (!binding || binding.exact !== exact || index.guards[key] !== 0 || binding.status !== "unknown")
        throw new Denied();
      binding.status = status;
      if (status === "notSent" || status === "rejected") delete index.guards[key];
      else index.guards[key] = now() + day;
      if (await this.save(doc, pk, index, bucket, receipts)) return report(binding);
    }
    throw new Unavailable();
  }
  async renew(grant: Metadata) {
    const pk = partition(grant.pk);
    const doc = await this.db.read(pk, indexId);
    if (!doc) return;
    const index = this.unpack<Index>(doc);
    // Renew only pages that could expire before the next idle deadline.
    for (const [bucket, expiry] of Object.entries(index.buckets)) {
      if (expiry > now() + indexLifetime) continue;
      const { doc: prior, requests } = await this.receipts(pk, index, bucket);
      const page = document(pk, bucket, receiptLifetime);
      if (!(await this.db.batch(pk, [this.pack(page, requests, prior)]))) throw new Unavailable();
      index.buckets[bucket] = page.idle_expiry;
    }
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
