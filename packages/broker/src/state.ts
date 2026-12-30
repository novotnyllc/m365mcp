import { parseUniqueJSON } from './body.ts';
import { Buffer } from 'node:buffer';
import { isIPv4 } from 'node:net';
import { createCipheriv, createDecipheriv, createHmac, randomBytes } from 'node:crypto';
import { digest, opaque, published, Denied, requireValid, type Client } from './clients.ts';
import type { Signals } from './signals.ts';
import type { Identity } from './entra.ts';

export type BrokerEnv = {
  ISSUER: string;
  ENTRA_CLIENT_ID: string;
  ENTRA_OIDC_ISSUER?: string;
  ENTRA_OIDC_SUBJECT?: string;
  ENTRA_OIDC: Pick<OidcTokenBinding, 'getToken'>;
  BROKER_KEYS: string;
  BROKER_POLICY: string;
};

export type Tenant = { label?: string; invited: string[]; scopes: string[] };
// Builds that write levels-v1 can ignore what a person turned on, so they must not accept these records.
// Builds that write a bare levels-v2 accept them and trust token rows as stored.
export const recordFormat = 'levels-v2:tokens:';
// Stored connections in any other format end once, at upgrade.
const readable = ['levels-v1:', 'levels-v2:'];
// Unfinished public sign-ins from one source. Leaves room for retries and for several people behind one address.
const sourceLimit = 16;

export type Policy = { version: string; tenants: Record<string, Tenant> };

export const guid = /^[a-f0-9]{8}-(?:[a-f0-9]{4}-){3}[a-f0-9]{12}$/;
function strings(items: unknown): items is string[] {
  return Array.isArray(items) && items.every(item => typeof item === 'string' && item.length > 0)
    && new Set(items).size === items.length;
}

export function workloadScope(scope: string) {
  return typeof scope === 'string' && /^[a-zA-Z0-9][\w.-]*$/.test(scope) &&
    !['openid', 'profile', 'offline_access', 'email'].includes(scope.toLowerCase());
}

export function policy(env: BrokerEnv, sharedScopes?: string[]): Policy {
  const url = new URL(env.ISSUER);
  requireValid(url.protocol === 'https:' && url.origin === env.ISSUER && guid.test(env.ENTRA_CLIENT_ID));
  const parsed = parseUniqueJSON(env.BROKER_POLICY) as Policy;
  requireValid(parsed && Object.keys(parsed).every(k => k === 'version' || k === 'tenants'));
  requireValid(typeof parsed.version === 'string' && parsed.version && parsed.tenants &&
    typeof parsed.tenants === 'object' && !Array.isArray(parsed.tenants));
  for (const [tid, tenant] of Object.entries(parsed.tenants)) {
    requireValid(tenant && Object.keys(tenant).every(k => ['label', 'invited', 'scopes'].includes(k)));
    requireValid(tenant.label === undefined || (typeof tenant.label === 'string' &&
      tenant.label.trim() && tenant.label.length <= 128 && !/[\p{Cc}\p{Cf}\p{Zl}\p{Zp}]/u.test(tenant.label)));
    requireValid(guid.test(tid) && strings(tenant.invited) && tenant.invited.every(oid => guid.test(oid)));
    if (!sharedScopes || tenant.scopes !== undefined) {
      requireValid(strings(tenant.scopes) && tenant.scopes.every(workloadScope));
    }
    // Normalize old invitations before computing the policy version and checking existing grants.
    if (sharedScopes) tenant.scopes = sharedScopes;
  }
  return parsed;
}

export function subject(identity: Pick<Identity, 'tid' | 'oid'>) {
  return digest(JSON.stringify([identity.tid, identity.oid]));
}

// One subscriber can hold a whole /48, so IPv6 counts by that prefix. Anything that is not an address shares one bucket.
function network(address: string) {
  if (isIPv4(address)) return address;
  const url = /^[\da-f:.]+$/i.test(address) ? URL.parse(`http://[${address}]`) : null;
  if (!url) return 'invalid';
  const [head = [], tail] = url.hostname.slice(1, -1).split('::').map(part => part.split(':').filter(Boolean));
  const zeros = tail ? Array<string>(8 - head.length - tail.length).fill('0') : [];
  return [...head, ...zeros, ...tail ?? []].slice(0, 3).join(':');
}

export type RecordBinding = {
  lineage: string;
  generation: number;
  subject: string;
  expires: number;
};

type Kind = 'browser' | 'code' | 'family' | 'download';
type Sealed = RecordBinding & { id: string; kind: Kind; kid: string; body: string };
export type Token = { id: string; kind: 'access' | 'refresh' | 'spent' | 'redeemed'; lineage: string; generation: number; expires: number };
type KeyRing = { active: string; keys: Record<string, string> };

export class Keyring {
  readonly #ring: KeyRing;
  readonly #context: string;

  constructor(env: BrokerEnv, audience: string) {
    const ring: KeyRing = JSON.parse(env.BROKER_KEYS);
    requireValid(typeof ring.active === 'string' && ring.active && Object.hasOwn(ring.keys, ring.active));
    for (const key of Object.values(ring.keys)) {
      requireValid(typeof key === 'string' && /^[a-zA-Z0-9_-]{43}$/.test(key) &&
        Buffer.from(key, 'base64url').toString('base64url') === key);
    }
    this.#ring = ring;
    // Client identity is authenticated inside sealed state.
    this.#context = JSON.stringify([env.ISSUER + '/mcp', env.ENTRA_CLIENT_ID, audience]);
  }

  #key(kid: string) {
    const key = this.#ring.keys[kid];
    if (!key || !Object.hasOwn(this.#ring.keys, kid)) throw new Error('Missing encryption key');
    return Buffer.from(key, 'base64url');
  }

  get active() { return this.#ring.active; }

  // Keyed, because a plain digest of an IPv4 address can be reversed by trying them all.
  mac(value: string) {
    return createHmac('sha256', this.#key(this.active)).update(value).digest('base64url');
  }

  seal(aad: readonly unknown[], value: unknown) {
    const kid = this.active;
    const iv = randomBytes(12);
    const cipher = createCipheriv('aes-256-gcm', this.#key(kid), iv);
    cipher.setAAD(Buffer.from(JSON.stringify([this.#context, kid, aad])));
    const bytes = Buffer.concat([iv, cipher.update(Buffer.from(JSON.stringify(value))), cipher.final(), cipher.getAuthTag()]);
    return JSON.stringify([kid, bytes.toString('base64url')]);
  }

  open<T>(aad: readonly unknown[], sealed: string): T {
    const [kid, body] = JSON.parse(sealed);
    const bytes = Buffer.from(body, 'base64url');
    const cipher = createDecipheriv('aes-256-gcm', this.#key(kid), bytes.subarray(0, 12));
    cipher.setAAD(Buffer.from(JSON.stringify([this.#context, kid, aad])));
    cipher.setAuthTag(bytes.subarray(-16));
    const plain = Buffer.concat([cipher.update(bytes.subarray(12, -16)), cipher.final()]);
    return JSON.parse(plain.toString());
  }
}

export class Vault {
  readonly storage: DurableObjectStorage;
  readonly sql: SqlStorage;
  readonly #keys: Keyring;
  readonly signals: Signals;

  constructor(storage: DurableObjectStorage, env: BrokerEnv, audience: string, signals: Signals) {
    this.storage = storage;
    this.signals = signals;
    this.sql = storage.sql;
    this.#keys = new Keyring(env, audience);
    this.sql.exec(`CREATE TABLE IF NOT EXISTS broker_records(
        id TEXT PRIMARY KEY, kind TEXT, lineage TEXT, generation INTEGER, subject TEXT, expires INTEGER, kid TEXT, body TEXT);
      CREATE INDEX IF NOT EXISTS broker_expiry ON broker_records(expires);
      CREATE INDEX IF NOT EXISTS broker_lineage ON broker_records(lineage);
      CREATE TABLE IF NOT EXISTS broker_tokens(
        id TEXT PRIMARY KEY, kind TEXT, lineage TEXT, generation INTEGER, expires INTEGER);
      CREATE INDEX IF NOT EXISTS broker_token_lineage ON broker_tokens(lineage);
      CREATE INDEX IF NOT EXISTS broker_token_expiry ON broker_tokens(expires);
      CREATE TABLE IF NOT EXISTS broker_profiles(subject TEXT PRIMARY KEY, profile TEXT UNIQUE)`);
  }

  // The identifier carries its own sealed registration, so open registration stores nothing.
  register(value: Client) {
    return 'dcr.' + Buffer.from(this.#keys.seal(['registration'], value)).toString('base64url');
  }

  async client(id: string, issuer: string, source: string): Promise<Client> {
    if (!id.startsWith('dcr.')) return published(id, issuer, source);
    try {
      return this.#keys.open<Client>(['registration'], Buffer.from(id.slice(4), 'base64url').toString());
    } catch {
      throw new Denied('client');
    }
  }

  #aad({ id, kind, lineage, generation, subject, expires, kid }: Omit<Sealed, 'body'>) {
    return ['broker', id, kind, lineage, generation, subject, expires, kid];
  }

  put(kind: Kind, id: string, binding: RecordBinding, value: unknown) {
    const { lineage, generation, subject, expires } = binding;
    const kid = this.#keys.active;
    const body = this.#keys.seal(this.#aad({ id, kind, lineage, generation, subject, expires, kid }), value);
    this.sql.exec('INSERT OR REPLACE INTO broker_records VALUES (?,?,?,?,?,?,?,?)',
      id, kind, lineage, generation, subject, expires, kid, body);
  }

  #open<T>(row: Sealed): T {
    try {
      return this.#keys.open<T>(this.#aad(row), row.body);
    } catch (error) {
      this.signals.count('decrypt');
      throw error;
    }
  }

  read<T>(kind: Kind, id: string): T | undefined {
    const row = this.sql.exec<Sealed>('SELECT * FROM broker_records WHERE id=? AND kind=? AND expires>?',
      id, kind, Date.now()).toArray()[0];
    return row && this.#open<T>(row);
  }

  consume<T>(kind: Kind, id: string, check: (value: T) => void): T {
    return this.storage.transactionSync(() => {
      const value = this.read<T>(kind, id);
      requireValid(value, 'spent');
      check(value);
      this.sql.exec('DELETE FROM broker_records WHERE id=?', id);
      return value;
    });
  }

  // Stands in for a person until a sign-in identifies one. Empty without the header, where only the total limit applies.
  source(address: string | null) {
    return address === null ? '' : 'source:' + this.#keys.mac(network(address));
  }

  admit(source?: string) {
    // Bound the number of unfinished public sign-ins, in total and from one source.
    // Reserve 64 active records for invited users completing sign-in.
    // shortcut: many sources together can still fill the total, add an edge rate limit on /authorize when that happens
    const { count, starts, own } = this.sql.exec<{ count: number; starts: number; own: number }>(`
      SELECT count(*) AS count, count(CASE WHEN kind='browser' AND (subject='' OR subject LIKE 'source:%') THEN 1 END) AS starts,
      count(CASE WHEN subject=? THEN 1 END) AS own
      FROM broker_records WHERE kind IN ('browser','code') AND expires>?`, source ?? '', Date.now()).one();
    this.signals.check(count < 256 && (source === undefined || (starts < 192 && (!source || own < sourceLimit))), 'admission');
  }

  checkPolicy(version: string) {
    this.signals.check(this.sql.exec<{ version: string }>(
      'SELECT version FROM broker_policy WHERE id=1').one().version === version, 'stale');
  }

  profile(identity: Identity) {
    return this.sql.exec<{ profile: string }>('SELECT profile FROM broker_profiles WHERE subject=?',
      subject(identity)).one().profile;
  }

  // Run on activation so even an unused grant cannot regain access after rollback.
  reconcile(policy: Policy, version: string, restrict: (id: string) => void) {
    this.storage.transactionSync(() => {
      this.cleanup();
      this.sql.exec('CREATE TABLE IF NOT EXISTS broker_policy(id INTEGER PRIMARY KEY, version TEXT)');
      const prior = this.sql.exec<{ version: string }>('SELECT version FROM broker_policy WHERE id=1').toArray()[0];
      if (!readable.some(format => prior?.version.startsWith(format))) {
        // Records in another credential format cannot be used here. Keep only unlinked replay evidence.
        this.sql.exec("DELETE FROM broker_tokens WHERE kind NOT IN ('spent','redeemed')");
        this.sql.exec("UPDATE broker_tokens SET lineage=''");
        this.sql.exec('DELETE FROM broker_records');
      }
      if (prior?.version !== version) {
        this.sql.exec("DELETE FROM broker_records WHERE kind!='family'");
        // Older builds could leave tokens linked to an unfinished browser flow.
        for (const { lineage } of this.sql.exec<{ lineage: string }>(`
          SELECT DISTINCT lineage FROM broker_tokens WHERE lineage!=''
          AND NOT EXISTS (SELECT 1 FROM broker_records WHERE id=broker_tokens.lineage)`).toArray()) {
          this.invalidate(lineage);
        }
        this.sql.exec('INSERT OR REPLACE INTO broker_policy VALUES (1,?)', version);
      }
      const invited = new Set<string>();
      for (const [tid, tenant] of Object.entries(policy.tenants)) {
        for (const oid of tenant.invited) {
          const pair = subject({ tid, oid });
          invited.add(pair);
          this.sql.exec('INSERT OR IGNORE INTO broker_profiles VALUES (?,?)', pair, opaque());
        }
      }
      for (const row of this.sql.exec<{ subject: string }>('SELECT subject FROM broker_profiles').toArray()) {
        if (!invited.has(row.subject)) this.sql.exec('DELETE FROM broker_profiles WHERE subject=?', row.subject);
      }
      for (const { id } of this.sql.exec<{ id: string }>("SELECT id FROM broker_records WHERE kind='family'").toArray()) {
        restrict(id);
      }
      const rows = this.sql.exec<{ id: string }>('SELECT id FROM broker_records WHERE kid!=?', this.#keys.active).toArray();
      for (const { id } of rows) {
        const row = this.sql.exec<Sealed>('SELECT * FROM broker_records WHERE id=?', id).one();
        this.put(row.kind, id, row, this.#open(row));
      }
    });
  }

  recordToken(kind: Token['kind'], id: string, { lineage, generation }: RecordBinding, expires: number) {
    this.sql.exec('INSERT INTO broker_tokens VALUES (?,?,?,?,?)', id, kind, lineage, generation, expires);
  }

  token(id: string) {
    return this.sql.exec<Token>('SELECT * FROM broker_tokens WHERE id=? AND expires>?', id, Date.now()).toArray()[0];
  }

  // Unauthenticated. Only for a connection last sealed by a build that kept its tokens nowhere else.
  storedTokens({ lineage, generation }: RecordBinding) {
    return this.sql.exec<Pick<Token, 'id' | 'kind' | 'expires'>>(`SELECT id, kind, expires FROM broker_tokens
      WHERE lineage=? AND generation=? AND kind IN ('access','refresh') ORDER BY rowid`, lineage, generation).toArray();
  }

  // Called inside the replay or revocation transaction.
  retireGeneration({ lineage, generation }: Token) {
    if (!lineage) return;
    const current = this.sql.exec(`SELECT 1 FROM broker_records
      WHERE id=? AND lineage=? AND kind='family' AND generation=? AND expires>?`,
    lineage, lineage, generation, Date.now()).toArray();
    if (current.length) this.invalidate(lineage);
  }

  invalidate(lineage: string) {
    // Keep unlinked replay evidence until the original absolute cutoff.
    this.sql.exec("DELETE FROM broker_tokens WHERE lineage=? AND kind IN ('access','refresh')", lineage);
    this.sql.exec("UPDATE broker_tokens SET lineage='' WHERE lineage=?", lineage);
    this.sql.exec('DELETE FROM broker_records WHERE lineage=?', lineage);
  }

  cleanup() {
    const now = Date.now();
    for (const row of this.sql.exec<{ lineage: string }>(
      "SELECT lineage FROM broker_records WHERE expires<=? AND kind='family'", now).toArray()) {
      this.invalidate(row.lineage);
    }
    this.sql.exec('DELETE FROM broker_records WHERE expires<=?', now);
    this.sql.exec('DELETE FROM broker_tokens WHERE expires<=?', now);
  }

  async schedule() {
    const { next } = this.sql.exec<{ next: number | null }>(`SELECT min(expiry) AS next FROM (
      SELECT min(expires) AS expiry FROM broker_records UNION ALL SELECT min(expires) AS expiry FROM broker_tokens
    )`).one();
    const earliest = next ?? Infinity;
    if (Number.isFinite(earliest)) {
      const alarm = await this.storage.getAlarm();
      if (alarm === null || alarm > earliest) await this.storage.setAlarm(earliest);
    }
  }
}
