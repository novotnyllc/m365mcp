import { requireValid } from './clients.ts';

// Append only. The index identifies the fixed SQLite slots for each reason.
const reasons = [
  'callback_binding', 'identity', 'worker_identity', 'code_reuse', 'refresh_reuse', 'stale',
  'replacement', 'decrypt', 'admission', 'upstream', 'timeout', 'scope', 'renewed',
  'effect_proposed', 'effect_completed', 'effect_accepted', 'effect_rejected', 'effect_unknown',
  'effect_denied', 'guest_start', 'guest_limit', 'guest_denied', 'guest_failed',
  'backend_denied', 'backend_failure',
] as const;
export type Reason = typeof reasons[number];
const day = 86_400_000;
const keep = 7;
const limit = 1024;

// One installation, no per-request context. Counting in memory lets a failed
// authority transaction roll back without erasing the observation or writing
// telemetry between a dispatch claim and the start of its outbound request.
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
      this.#prune();
    } catch {
      // Counter availability never gates authorization.
    }
  }

  count(reason: Reason) {
    if (!reasons.includes(reason)) return;
    const today = Math.floor(Date.now() / day);
    if (this.#day !== today) {
      this.#day = today;
      this.#pending.clear();
      this.#full.clear();
    }
    if (!this.#full.has(reason)) this.#pending.set(reason, Math.min(limit, (this.#pending.get(reason) ?? 0) + 1));
  }

  check(condition: unknown, reason: Reason): asserts condition {
    if (!condition) this.count(reason);
    requireValid(condition);
  }

  #prune() {
    const cutoff = Math.floor(Date.now() / day) - keep;
    this.#storage.sql.exec('DELETE FROM broker_signals WHERE utc_day<=?', cutoff);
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
        'SELECT min(utc_day) AS first FROM broker_signals').one();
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
