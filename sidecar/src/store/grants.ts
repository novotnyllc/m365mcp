import { Actions, purgeActions } from "./actions.ts";
import { legacyUntil } from "../permissions.ts";
import { createHmac, randomBytes } from "node:crypto";
import type { Config } from "../config.ts";
import { open, seal } from "../crypto/envelope.ts";
import { challenge, equal } from "../crypto/pkce.ts";
import { digest, issue, verify, type Token } from "../crypto/tokens.ts";
import { SessionCache, type Session, type SessionLoad } from "./session-cache.ts";
import {
  active,
  Denied,
  InvalidScope,
  now,
  ReplayDenied,
  Unavailable,
  type Approval,
  type Change,
  type Credentials,
  type Document,
  type Identity,
  type Metadata,
  type RequestBinding,
  type Store,
} from "./types.ts";

interface Pair {
  access_token: string;
  refresh_token: string;
  token_type: string;
  scope: string;
  expires_in: number;
}
interface Consent extends RequestBinding, Identity {
  policy?: string;
  csrf: string;
  label: string;
  refresh: string;
}
interface Code {
  challenge: string;
  redirect_uri: string;
  credentials: Credentials;
}
type Policy = (user: Consent | Approval | Metadata) => boolean;
type Refresh = (grant: Metadata, refresh: string) => Promise<Credentials>;
const idle = 90 * 86400;

function checkScope(grant: Metadata, requested?: string[]) {
  if (requested && (requested.length !== grant.scopes.length || !grant.scopes.every((s) => requested.includes(s))))
    throw new InvalidScope();
}

function metadata(
  user: Identity & { client_id: string },
  pk: string,
  type: Metadata["type"],
  ttl: number,
): Metadata {
  return {
    pk,
    id: type,
    type,
    tid: user.tid,
    oid: user.oid,
    client_id: user.client_id,
    preset: "",
    scopes: [],
    status: "active",
    created_at: now(),
    last_used_at: now(),
    idle_expiry: now() + ttl,
  };
}
function ttl(meta: Metadata) {
  const seconds = Math.min(meta.idle_expiry, meta.absolute_expiry ?? Infinity) - now();
  if (seconds <= 0) throw new Denied();
  return seconds;
}
function create(doc: Document): Change {
  return { kind: "create", id: doc.id, doc };
}
function replace(previous: Document, doc: Document): Change {
  if (!previous._etag) throw Error();
  return { kind: "replace", id: doc.id, doc, etag: previous._etag };
}
function tombstone(doc: Document, status: "consumed" | "revoked"): Document {
  return { ...doc, status, box: undefined, _etag: undefined, ttl: doc.type === "consent" ? 600 : 60 };
}

export async function revokeFamily(db: Store, pk: string, replay?: { proof: string; evict: () => void }) {
  for (let i = 0; i < 5; i++) {
    const grant = await db.read(pk, "grant");
    // Check the exact grant version being revoked, including after a racing rotation.
    if (
      replay &&
      (typeof grant?.code_replay_proof !== "string" || !equal(grant.code_replay_proof, replay.proof))
    )
      throw new Denied();
    // Only a proven replay can evict. Cover in-flight loads and lost batch acknowledgements.
    replay?.evict();
    if (!grant) return false;
    if (grant.status === "revoked") {
      await purgeActions(db, grant);
      return false;
    }
    try {
      const ids = await db.children(pk);
      const remove = ids.map((id): Change => ({ kind: "delete", id }));
      if (await db.batch(pk, [replace(grant, tombstone(grant, "revoked")), ...remove])) {
        await purgeActions(db, grant);
        return true;
      }
    } catch (error) {
      // The grant batch may have committed before its reply was lost.
      // Recheck before clearing the separately partitioned action state.
      if (grant.preset.startsWith("p2.") && (await db.read(pk, "grant"))?.status === "revoked")
        await purgeActions(db, grant);
      throw error;
    } finally {
      replay?.evict();
    }
  }
  throw new Unavailable();
}

export class Grants {
  readonly config: Config;
  readonly db: Store;
  readonly allowed: Policy;
  readonly refresh: Refresh;
  private cache = new SessionCache();
  constructor(config: Config, db: Store, allowed: Policy, refresh: Refresh) {
    this.config = config;
    this.db = db;
    this.allowed = allowed;
    this.refresh = refresh;
  }
  private encrypt(meta: Metadata, secret: Buffer, data: unknown): Document {
    return { ...meta, _etag: undefined, ttl: ttl(meta), box: seal(this.config, meta, secret, data) };
  }
  async saveConsent(cookie: Token, data: Consent) {
    if (!this.allowed(data)) throw new Denied();
    const meta = metadata(data, "consent:" + cookie.id, "consent", 600);
    if (!(await this.db.batch(meta.pk, [create(this.encrypt(meta, cookie.secret, data))]))) throw new Denied();
  }
  async consent(cookie: Token, csrf?: string) {
    const doc = await this.db.read("consent:" + cookie.id, "consent");
    if (!doc?.box || !active(doc) || !this.allowed(doc)) throw new Denied();
    const data = open<Consent>(this.config, doc, cookie.secret, doc.box);
    if (!this.allowed(data)) throw new Denied();
    if (csrf !== undefined && !equal(csrf, data.csrf)) throw new Denied();
    // Validate the choice before consuming the exact document that was read.
    // Corrections cannot extend the deadline or bypass the conditional write.
    const consume = async () => {
      if (csrf === undefined || !active(doc) ||
          !(await this.db.batch(doc.pk, [replace(doc, tombstone(doc, "consumed"))])))
        throw new Denied();
    };
    return { data, consume };
  }
  async completeInteraction(cookie: Token, user: Approval) {
    const meta = metadata(user, "consent:" + cookie.id, "consent", 600);
    const marker: Document = { ...meta, id: "interaction", status: "consumed", ttl: 600 };
    return this.db.batch(meta.pk, [create(marker)]);
  }
  async code(auth: Approval, credentials: Credentials) {
    if (!this.allowed(auth)) throw new Denied();
    const token = issue(this.config, "code");
    const meta = { ...metadata(auth, "grant:" + token.id, "code", 60), preset: auth.preset, scopes: auth.scopes };
    const data: Code = { challenge: auth.challenge, redirect_uri: auth.redirect_uri, credentials };
    if (!(await this.db.batch(meta.pk, [create(this.encrypt(meta, token.secret, data))]))) throw new Denied();
    return token.raw;
  }
  private pair(id: string, grant: Metadata, key: Buffer, credentials: Credentials) {
    const access = issue(this.config, "access", id);
    const refresh = issue(this.config, "refresh", id);
    const expires = Math.min(
      now() + 3600,
      credentials.expires,
      grant.idle_expiry,
      grant.absolute_expiry ?? Infinity,
    );
    const wrap = (token: Token, type: "access" | "refresh", expiry: number) =>
      create(
        this.encrypt(
          { ...grant, code_replay_proof: undefined, id: digest(token.raw), type, idle_expiry: expiry },
          token.secret,
          key.toString("base64url"),
        ),
      );
    const pair: Pair = {
      access_token: access.raw,
      refresh_token: refresh.raw,
      token_type: "Bearer",
      scope: grant.scopes.join(" "),
      expires_in: expires - now(),
    };
    return { pair, writes: [wrap(access, "access", expires), wrap(refresh, "refresh", grant.idle_expiry)] };
  }
  async redeem(raw: string, client: string, redirect: string, verifier: string, requested?: string[]) {
    const code = verify(this.config, "code", raw);
    if (!code || !/^[A-Za-z0-9._~-]{43,128}$/.test(verifier)) throw new Denied();
    const pk = "grant:" + code.id;
    const pkce = challenge(verifier);
    const proof = createHmac("sha384", code.secret)
      .update("code-replay:v1:")
      .update(JSON.stringify([client, redirect, pkce]))
      .digest("base64url");
    const doc = await this.db.read(pk, "code");
    if (!doc || doc.status === "consumed") return this.codeReplay(pk, proof);
    if (!doc.box || !active(doc) || !this.allowed(doc) || doc.client_id !== client) throw new Denied();
    const data = open<Code>(this.config, doc, code.secret, doc.box);
    if (data.redirect_uri !== redirect || !equal(data.challenge, pkce)) throw new Denied();
    checkScope(doc, requested);
    const grant = {
      ...metadata(doc, pk, "grant", idle),
      code_replay_proof: proof,
      preset: doc.preset,
      scopes: doc.scopes,
      absolute_expiry: this.config.ABSOLUTE_GRANT_TTL_S && now() + this.config.ABSOLUTE_GRANT_TTL_S,
    };
    const key = randomBytes(32);
    const { pair, writes } = this.pair(code.id, grant, key, data.credentials);
    if (
      !(await this.db.batch(pk, [
        replace(doc, tombstone(doc, "consumed")),
        create(this.encrypt(grant, key, data.credentials)),
        ...writes,
      ]))
    )
      return this.codeReplay(pk, proof);
    return pair;
  }
  private async codeReplay(pk: string, proof: string): Promise<never> {
    const revoked = await revokeFamily(this.db, pk, { proof, evict: () => this.cache.evict(pk, "revoked") });
    if (!revoked) throw new Denied();
    throw new ReplayDenied();
  }
  private async invalidate(pk: string): Promise<never> {
    await this.remove(pk);
    throw new Denied();
  }
  private async remove(pk: string) {
    this.cache.evict(pk, "revoked");
    try {
      return await revokeFamily(this.db, pk);
    } finally {
      this.cache.evict(pk, "revoked");
    }
  }
  async revoke(raw: string, client?: string) {
    const token = verify(this.config, "access", raw) ?? verify(this.config, "refresh", raw);
    if (!token) return;
    const pk = "grant:" + token.id;
    if (client && (await this.db.read(pk, "grant"))?.client_id !== client) return;
    await this.remove(pk);
  }
  private async load(token: Token, type: "access" | "refresh", client?: string, requested?: string[]) {
    const pk = "grant:" + token.id;
    const grant = await this.db.read(pk, "grant");
    if (!grant?.box || !active(grant) || (client !== undefined && grant.client_id !== client)) throw new Denied();
    if (!this.allowed(grant)) return this.invalidate(pk);
    checkScope(grant, requested);
    const item = await this.db.read(pk, digest(token.raw));
    if (type === "refresh" && (!item || item.idle_expiry <= now())) {
      if (!(await this.remove(pk))) throw new Denied();
      throw new ReplayDenied();
    }
    if (!item?.box || item.type !== type || item.client_id !== grant.client_id) throw new Denied();
    if (item.status === "retired" && type === "refresh") {
      const grace = open<{ pair: Pair; expires: number }>(this.config, item, token.secret, item.box);
      if (grace.expires <= now()) throw new Denied();
      return { grace: { ...grace.pair, expires_in: grace.expires - now() } } as const;
    }
    if (!active(item)) throw new Denied();
    const key = Buffer.from(open<string>(this.config, item, token.secret, item.box), "base64url");
    const creds = open<Credentials>(this.config, grant, key, grant.box);
    return { grant, item, key, creds } as const;
  }
  private async renew(grant: Metadata, creds: Credentials) {
    try {
      return await this.cache.refresh(grant.pk, () => this.refresh(grant, creds.refresh));
    } catch (error) {
      if (error instanceof Denied) return this.invalidate(grant.pk);
      throw error;
    }
  }
  async rotate(raw: string, client: string, requested?: string[]): Promise<Pair> {
    const token = verify(this.config, "refresh", raw);
    if (!token) throw new Denied();
    for (let attempt = 0; attempt < 5; attempt++) {
      const loaded = await this.load(token, "refresh", client, requested);
      if (loaded.grace) return loaded.grace;
      const { grant, item, key, creds } = loaded;
      // A grant and its live children must fit in one 100-operation revocation batch.
      if ((await this.db.children(grant.pk)).length > 97) throw new Unavailable();
      if (grant.preset.startsWith("p2.")) await new Actions(this.config, this.db).renew(grant);
      const fresh = await this.renew(grant, creds);
      if (!active(grant) || !active(item)) throw new Denied();
      const updated = { ...grant, last_used_at: now(), idle_expiry: now() + idle };
      if (this.config.M365_LISTENER_DIGEST && grant.preset.startsWith("p1.")) {
        updated.absolute_expiry = Math.min(grant.absolute_expiry ?? Infinity, legacyUntil);
        if (!active(updated)) throw new Denied();
      }
      const { pair, writes } = this.pair(token.id, updated, key, fresh);
      const retired = this.encrypt({ ...item, status: "retired", idle_expiry: now() + 30 }, token.secret, {
        pair,
        expires: now() + pair.expires_in,
      });
      if (
        await this.db.batch(grant.pk, [
          replace(item, retired),
          replace(grant, this.encrypt(updated, key, fresh)),
          ...writes,
        ])
      ) {
        this.cache.evict(grant.pk, "rotated");
        return pair;
      }
    }
    throw new Unavailable();
  }
  async session(raw: string, admit?: (pk: string) => void): Promise<Session> {
    const token = verify(this.config, "access", raw);
    if (!token) throw new Denied();
    const pk = "grant:" + token.id;
    admit?.(pk);
    const cached = this.cache.get(raw);
    if (cached) return this.allowed(cached) ? cached : this.invalidate(cached.pk);
    return this.cache.hydrate(raw, pk, (state) => this.hydrate(token, state));
  }
  // A point read under session consistency can be stale on another replica.
  // The conditional write serializes this decision against revocation at the
  // partition owner. Never use a cached or coalesced load for a broker check.
  async authoritative(raw: string): Promise<Session> {
    const token = verify(this.config, "access", raw);
    if (!token) throw new Denied();
    return this.hydrate(token, { rotated:false, revoked:false }, true);
  }
  async confirmGrant(expected: Metadata) {
    // Hydration, rotation and simultaneous approvals can all replace a
    // still-active grant. Only a failed condition permits another attempt.
    for (let attempt = 0; attempt < 5; attempt++) {
      const grant = await this.db.read(expected.pk, "grant");
      if (!grant?.box || grant.type !== "grant" || !active(grant) || !this.allowed(grant) ||
          grant.tid !== expected.tid || grant.oid !== expected.oid || grant.client_id !== expected.client_id ||
          grant.preset !== expected.preset || grant.created_at !== expected.created_at) throw new Denied();
      if (!(await this.db.batch(grant.pk, [replace(grant, { ...grant, _etag: undefined, ttl: ttl(grant) })])))
        continue;
      if (!active(grant)) throw new Denied();
      return grant;
    }
    throw new Unavailable();
  }
  private async hydrate(token: Token, state: SessionLoad, authoritative = false) {
    const stale = () => {
      if (state.revoked) throw new Denied();
      return state.rotated;
    };
    for (let attempt = 0; attempt < 5; attempt++) {
      // Rotation replaces credentials but leaves prior access tokens valid until expiry.
      state.rotated = false;
      if (state.revoked) throw new Denied();
      const loaded = await this.load(token, "access");
      if (stale()) continue;
      if (loaded.grace) throw new Denied();
      const { grant, item, key, creds } = loaded;
      const fresh = creds.expires <= now() + 60 ? await this.renew(grant, creds) : creds;
      const updated = { ...grant, last_used_at: now() };
      if (authoritative || fresh !== creds || grant.last_used_at <= now() - 60) {
        const checks = [replace(grant, this.encrypt(updated, key, fresh))];
        if (authoritative) checks.push(replace(item, {...item, _etag:undefined, ttl:ttl(item)}));
        if (!(await this.db.batch(grant.pk, checks))) continue;
      }
      if (stale()) continue;
      if (!active(item) || !active(grant) || fresh.expires <= now()) throw new Denied();
      const session = { ...updated, access: fresh.access };
      if (!authoritative) this.cache.put(token.raw, session, Math.min(item.idle_expiry, fresh.expires - 60));
      return session;
    }
    throw new Unavailable();
  }
}
