import { digest } from "../crypto/tokens.ts";
import { active, now, type Credentials, type Metadata } from "./types.ts";

export interface Session extends Metadata {
  access: string;
}
export interface SessionLoad {
  rotated: boolean;
  revoked: boolean;
}
export class SessionCache {
  private entries = new Map<string, { session: Session; until: number }>();
  private flights = new Map<string, Promise<Credentials>>();
  private loads = new Map<string, { pk: string; pending: Promise<Session>; state: SessionLoad }>();

  hydrate(raw: string, pk: string, load: (state: SessionLoad) => Promise<Session>) {
    const key = digest(raw);
    const existing = this.loads.get(key);
    if (existing) return existing.pending;
    const state = { rotated: false, revoked: false };
    const pending = load(state).finally(() => this.loads.delete(key));
    this.loads.set(key, { pk, pending, state });
    return pending;
  }

  get(raw: string) {
    const key = digest(raw);
    const entry = this.entries.get(key);
    if (!entry) return;
    this.entries.delete(key);
    if (entry.until <= now() || !active(entry.session)) return;
    this.entries.set(key, entry);
    return entry.session;
  }
  put(raw: string, session: Session, until: number) {
    const key = digest(raw);
    this.entries.set(key, { session, until: Math.min(now() + 60, until) });
    if (this.entries.size > 512) this.entries.delete(this.entries.keys().next().value!);
  }
  evict(pk: string, reason: "rotated" | "revoked") {
    for (const load of this.loads.values()) if (load.pk === pk) load.state[reason] = true;
    for (const [key, entry] of this.entries) if (entry.session.pk === pk) this.entries.delete(key);
  }
  refresh(pk: string, fn: () => Promise<Credentials>) {
    const pending = this.flights.get(pk);
    if (pending) return pending;
    const job = fn().finally(() => this.flights.delete(pk));
    this.flights.set(pk, job);
    return job;
  }
}
