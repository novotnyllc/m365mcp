import { Denied } from './clients.ts';

// Append only. The index identifies the fixed SQLite slots for each reason.
const reasons = [
  'callback_binding', 'identity', 'worker_identity', 'code_reuse', 'refresh_reuse', 'stale',
  null, 'decrypt', 'admission', 'upstream', 'timeout', 'scope', 'renewed',
  null, null, null, null, null, null, // Retired slots. Never reuse persisted counters.
  'guest_start', 'guest_limit', 'guest_denied', 'guest_failed',
  'backend_denied', 'backend_failure',
  'client', 'redirect', 'client_request',
  'consent', 'cookie', 'spent', 'no_bearer',
  'mcp_metadata', 'mcp_params', 'mcp_tool',
  'mcp_read_only', 'mcp_progress', 'mcp_selector', 'mcp_protocol',
] as const;
export type Reason = NonNullable<typeof reasons[number]>;
const day = 86_400_000;
const keep = 7;
const limit = 1024;
const attempts = 500;
const steps = ['/authorize', '/oauth/callback', '/oauth/consent', '/register', '/token', '/revoke', '/mcp'];

// One installation, no per-request context. Counting in memory lets a failed
// authority transaction roll back without erasing the observation or writing
// telemetry during an outbound request.
export class Signals {
  readonly #storage: DurableObjectStorage;
  readonly #pending = new Map<Reason, number>();
  readonly #full = new Set<Reason>();
  #day = -1;

  constructor(storage: DurableObjectStorage) {
    this.#storage = storage;
    try {
      storage.sql.exec(`CREATE TABLE IF NOT EXISTS broker_signals(
        slot INTEGER PRIMARY KEY, utc_day INTEGER, reason TEXT, total INTEGER)`);
      storage.sql.exec(`CREATE TABLE IF NOT EXISTS broker_attempts(
        id INTEGER PRIMARY KEY, at INTEGER, step TEXT, status INTEGER, reason TEXT)`);
      this.#prune();
    } catch {
      // Counter availability never gates authorization.
    }
  }

  count(reason: Reason) {
    if (!reason || !reasons.includes(reason)) return;
    const today = Math.floor(Date.now() / day);
    if (this.#day !== today) {
      this.#day = today;
      this.#pending.clear();
      this.#full.clear();
    }
    if (!this.#full.has(reason)) this.#pending.set(reason, Math.min(limit, (this.#pending.get(reason) ?? 0) + 1));
  }

  check(condition: unknown, reason: Reason): asserts condition {
    if (condition) return;
    this.count(reason);
    throw new Denied(reason, true);
  }

  // A short timeline of sign-in steps with no client, account or token data.
  // Successful tool calls are left out. The caps bound writes from anonymous traffic.
  attempt(step: string, status: number, reason?: Reason) {
    if (!steps.includes(step) || (step === '/mcp' && status < 400)) return;
    const now = Date.now();
    try {
      const { recent } = this.#storage.sql.exec<{ recent: number }>(
        'SELECT count(*) AS recent FROM broker_attempts WHERE at>?', now - 60_000).one();
      if (recent >= 120) return;
      this.#storage.sql.exec('INSERT INTO broker_attempts(at,step,status,reason) VALUES (?,?,?,?)', now, step, status, reason && reasons.includes(reason) ? reason : null);
      this.#storage.sql.exec('DELETE FROM broker_attempts WHERE id<=(SELECT max(id) FROM broker_attempts)-?', attempts);
      // Never wait here. The response already passed its final grant check.
      this.#wake((Math.floor(now / day) + keep) * day).catch(() => {});
    } catch {
      // Diagnostics never affect the response.
    }
  }

  #prune() {
    const cutoff = Math.floor(Date.now() / day) - keep;
    this.#storage.sql.exec('DELETE FROM broker_signals WHERE utc_day<=?', cutoff);
    this.#storage.sql.exec('DELETE FROM broker_attempts WHERE at<=?', (cutoff + 1) * day);
  }

  async #wake(expiry: number) {
    // The object also has earlier, security-critical cleanup deadlines.
    await this.#storage.transaction(async tx => {
      const alarm = await tx.getAlarm();
      if (alarm === null || alarm > expiry) await tx.setAlarm(expiry);
    });
  }

  async alarm() {
    try {
      this.#prune();
      const { first } = this.#storage.sql.exec<{ first: number | null }>(
        'SELECT min(utc_day) AS first FROM (SELECT utc_day FROM broker_signals UNION ALL SELECT at/? FROM broker_attempts)', day).one();
      if (first !== null) await this.#wake((first + keep) * day);
    } catch {
      // Expired slots are also filtered at inspection and pruned on activation.
    }
  }

  // Call outside transactions, before the final release check or after denial.
  async flush() {
    if (!this.#pending.size) return;
    const today = this.#day;
    const batch = new Map(this.#pending);
    this.#pending.clear();
    try {
      await this.#wake((today + keep) * day);
      if (today !== this.#day) return;
      for (const [reason, delta] of batch) {
        // Stable reason slots. The SQL cap also holds through object restarts.
        const slot = reasons.indexOf(reason) * keep + today % keep;
        const row = this.#storage.sql.exec<{ total: number }>(`
          INSERT INTO broker_signals VALUES (?, ?, ?, ?)
          ON CONFLICT(slot) DO UPDATE SET utc_day=excluded.utc_day, reason=excluded.reason,
            total=CASE WHEN utc_day=excluded.utc_day THEN min(?,total+excluded.total) ELSE excluded.total END
          WHERE utc_day<excluded.utc_day OR (utc_day=excluded.utc_day AND total<?)
          RETURNING total`, slot, today, reason, delta, limit, limit).toArray()[0];
        if (!row || row.total === limit) this.#full.add(reason);
      }
    } catch {
      // Drop on failure. Do not retry, log, or surface a storage error.
    }
  }
}
