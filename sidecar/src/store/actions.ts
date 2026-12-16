import { createHmac } from "node:crypto";
import type { Config } from "../config.ts";
import { open, seal } from "../crypto/envelope.ts";
import { random } from "../crypto/pkce.ts";
import { encode } from "../crypto/tokens.ts";
import type { Context, Direct } from "../dispatch.ts";
import { HttpError } from "../http/request.ts";
import { Denied, now, Unavailable, type Change, type Document, type Envelope, type Metadata, type Store } from "./types.ts";

const day = 86400;
const reviewWindow = 300;
const indexLifetime = 91 * day; // Beyond the grant's idle deadline. Renew on grant rotation.
const partition = (grant: string) => "actions:" + grant;
const indexId = "index";
const maxBindings = 256;
const maxPending = 16;

export type Outcome = "pending" | "expired" | "declined" | "completed" | "failed" | "unknown";
export interface Reference {
  pk: string;
  id: string;
  version: string;
  expires: number;
}
interface Binding {
  version: string;
  effect: string;
  exact: string;
  expires: number;
  status: Outcome;
  // A reconciliation can only retire a guard. It can never dispatch.
  reconcile?: string;
  duplicate?: boolean;
  returned?: number;
}
interface Index {
  key: string;
  tickets: Record<string, Binding>;
  guards: Record<string, string>;
}
interface LoadedIndex {
  index: Index;
  save(...changes: Change[]): Promise<boolean>;
}
type Revalidate = () => Promise<unknown>;
interface Payload {
  version: string;
  grant: Metadata;
  input: Direct;
  callback?: string;
  proof?: Envelope;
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
function outcome(ticket: Binding): Outcome {
  return ticket.status === "pending" && ticket.expires <= now() ? "expired" : ticket.status;
}
function reported(ticket: Binding) {
  if (ticket.duplicate) return {
    status: "unknown", matchingRequest: true,
    message: "A matching request may already have run. Do not repeat it.",
  };
  const status = outcome(ticket);
  return { status: ticket.reconcile && status === "pending" ? "unknown" : status };
}
function lookup(index: Index, ref: Reference) {
  const ticket = index.tickets[ref.id];
  if (!ticket || ticket.version !== ref.version || ticket.expires !== ref.expires) throw new Denied();
  return ticket;
}

type Decision = "approve" | "decline" | "reconcile";
function applyDecision(index: Index, ticket: Binding, id: string, decision: Decision): Change[] {
  if (decision === "decline") {
    ticket.status = "declined";
    return [];
  }
  const guard = index.guards[ticket.effect];
  if (decision === "reconcile") {
    const owner = guard && index.tickets[guard];
    if (!owner || ticket.reconcile !== guard || owner.status !== "unknown" ||
        !owner.returned || owner.returned + day > now()) throw new Denied();
    // Retain the original key binding throughout the new retry window.
    owner.returned = now();
    delete index.guards[ticket.effect];
  } else {
    if (ticket.reconcile || guard) throw new Denied();
    index.guards[ticket.effect] = id;
  }
  // Crash-safe default, including a lost Cosmos or listener reply.
  ticket.status = "unknown";
  const changes: Change[] = [];
  for (const [otherId, other] of Object.entries(index.tickets)) {
    if (other.effect === ticket.effect && outcome(other) === "pending") {
      other.status = "unknown";
      other.duplicate = true;
      changes.push({ kind: "delete", id: otherId });
    }
  }
  return changes;
}

// One bounded, encrypted index implements the key-to-effect bindings and
// effect-to-claim map. One ETag guards both, including first-use key creation.
// The random HMAC key survives a change of active envelope key. Actual payloads
// have independent, short TTLs and are deleted in the decision batch.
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
  private async load(pk: string, create = false) {
    const doc = await this.db.read(pk, indexId);
    if (!doc && !create) throw new Denied();
    const index: Index = doc ? this.unpack<Index>(doc) : { key: random(), tickets: {}, guards: {} };
    const save = (...changes: Change[]) => this.db.batch(pk, [
      this.pack(document(pk, indexId, indexLifetime), index, doc),
      ...changes,
    ]);
    return { index, save };
  }
  // Only retry an explicitly rejected condition. A thrown write could have
  // committed. Never repeat it or include a listener call in this loop.
  private async transition(
    ref: Reference, state: LoadedIndex, revalidate: Revalidate, apply: (index: Index, ticket: Binding) => Change[],
  ) {
    for (let attempt = 0; attempt < 5; attempt++) {
      if (attempt) {
        state = await this.load(ref.pk);
        await revalidate();
      }
      const changes = apply(state.index, lookup(state.index, ref));
      if (await state.save(...changes)) return;
    }
    throw new Unavailable();
  }
  private result(pk: string, id: string, binding: Binding) {
    const { version, expires } = binding;
    const ticket = id + "." + version;
    const status = outcome(binding);
    if (status !== "pending") return { ...reported(binding), ticket };
    const link = encode(this.config, "action-link", { pk, id, version, expires }, day);
    return {
      status: binding.reconcile ? "unknown" : "pending",
      ticket,
      approvalUrl: this.config.PUBLIC_BASE_URL + "/actions/" + link,
      expiresAt: new Date(expires * 1000).toISOString(),
      ...(binding.reconcile && { reconciliationRequired: true }),
    };
  }
  async create(context: Context, input: Direct) {
    const grant = context.session;
    const pk = partition(grant.pk);
    for (let attempt = 0; attempt < 4; attempt++) {
      const { index, save } = await this.load(pk, true);
      const { tickets, guards } = index;
      const id = mac(index, "request", input.requestId);
      const key = effect(index, input);
      const exact = mac(index, "exact", [input.operation, input.revision, input.arguments]);
      const previous = tickets[id];
      if (previous) {
        if (previous.effect !== key || previous.exact !== exact) throw new HttpError(400);
        return this.result(pk, id, previous);
      }
      for (const [otherId, other] of Object.entries(tickets)) {
        if (Math.max(other.expires, other.returned ?? 0) + day > now()) continue;
        if (guards[other.effect] === otherId) {
          // An ambiguous or abandoned dispatch stays guarded for the entire
          // grant lifetime, even after the normal retry window closes.
          if (other.status === "unknown") continue;
          delete guards[other.effect];
        }
        delete tickets[otherId];
      }
      if (Object.keys(tickets).length >= maxBindings ||
          Object.values(tickets).filter(t => outcome(t) === "pending").length >= maxPending)
        throw new HttpError(429);
      const version = random(16);
      const expires = Math.min(now() + reviewWindow, grant.idle_expiry, grant.absolute_expiry ?? Infinity);
      const entry: Binding = { version, effect: key, exact, expires, status: "pending" };
      const guard = guards[key];
      if (guard) {
        const owner = tickets[guard]!;
        if (owner.status === "unknown" && owner.returned && owner.returned + day <= now())
          entry.reconcile = guard;
        else {
          entry.duplicate = true;
          entry.status = "unknown";
        }
      }
      tickets[id] = entry;
      const changes: Change[] = [];
      if (entry.status === "pending") {
        const payload: Payload = { version, grant, input };
        changes.push(this.pack(document(pk, id, expires - now()), payload));
      }
      // A creator racing revocation either loses its index ETag or its
      // short-lived payload is included in the revocation purge.
      await context.fresh();
      if (await save(...changes)) return this.result(pk, id, entry);
    }
    throw new Unavailable();
  }
  async status(context: Context, ticket: string) {
    if (!/^[\w-]{43}\.[\w-]{22}$/.test(ticket)) throw new HttpError(400);
    const [id, version] = ticket.split(".");
    const pk = partition(context.session.pk);
    const doc = await this.db.read(pk, indexId);
    if (!doc) throw new HttpError(400);
    const binding = this.unpack<Index>(doc).tickets[id!];
    if (!binding || binding.version !== version) throw new HttpError(400);
    return reported(binding);
  }
  async review(ref: Reference) {
    const { pk, id, expires } = ref;
    const reviewed = await this.load(pk);
    const { index } = reviewed;
    const ticket = lookup(index, ref);
    const status = outcome(ticket);
    if (status !== "pending") return { status, reconcile: !!ticket.reconcile, duplicate: ticket.duplicate };
    const doc = await this.db.read(pk, id);
    if (!doc) throw new Denied();
    const payload = this.unpack<Payload>(doc);
    if (partition(payload.grant.pk) !== pk || payload.version !== ticket.version ||
        effect(index, payload.input) !== ticket.effect || mac(index, "request", payload.input.requestId) !== id)
      throw new Denied();

    // Re-read after each transition. Only the exact callback or browser
    // proof that won this version can advance a pending ticket.
    const update = async (next: Pick<Payload, "callback" | "proof">) => {
      const body: Payload = { version: payload.version, grant: payload.grant, input: payload.input, ...next };
      if (!(await this.db.batch(pk, [this.pack(document(pk, id, expires - now()), body, doc)])))
        throw new Denied();
    };
    const decide = (decision: Decision, revalidate: Revalidate) => {
      const retry = async () => {
        // A different browser proof must never inherit this decision.
        if ((await this.db.read(pk, id))?._etag !== doc._etag) throw new Denied();
        await revalidate();
      };
      return this.transition(ref, reviewed, retry, (index, current) => {
        if (outcome(current) !== "pending" || current.effect !== ticket.effect ||
            current.exact !== ticket.exact || current.reconcile !== ticket.reconcile) throw new Denied();
        const changes = applyDecision(index, current, id, decision);
        // Conditional replacement also checks the exact browser proof version.
        // Remove the payload and delegated credential in the same transaction.
        const tombstone = document(pk, id, Math.min(60, expires - now()));
        tombstone.status = "consumed";
        return [write(tombstone, doc), ...changes];
      });
    };
    return { status, payload, reconcile: !!ticket.reconcile, update, decide };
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
  async finish(ref: Reference, status: "failed" | "completed" | "unknown", revalidate: Revalidate) {
    await this.transition(ref, await this.load(ref.pk), revalidate, (index, ticket) => {
      if (index.guards[ticket.effect] !== ref.id || ticket.status !== "unknown" || ticket.returned)
        throw new Denied();
      ticket.status = status;
      ticket.returned = now();
      return [];
    });
  }
}

// This also runs from CLI revocation, which has no master keys. Seal off
// creators first, then purge pending and consumed rows in bounded batches.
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
