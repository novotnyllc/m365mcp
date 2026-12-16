import { z } from "zod";
import { launchLimit } from "../../sidecar/src/analysis-cost.ts";
import { allowance, binding, timeout, type Binding, type Reply } from "../../sidecar/src/analysis-wire.ts";
import type { Change, Store } from "./store.ts";

// The admission ETag serializes launches, the emergency stop and reconciliation
// across revisions. Only the four active leases live in this non-expiring item.
const lease = binding.extend({
  started: z.int().nonnegative(),
  stage: z.enum(["reserved", "creating", "running", "uncertain"]),
  guest: z.string().min(1).max(256).optional(),
  deleted: z.boolean().optional(),
});
const admission = z.object({
  paused: z.boolean(),
  incident: z.boolean(),
  active: z.array(lease).max(4),
  sweepUntil: z.int().nonnegative(),
  scanning: z.boolean(),
});
type State = z.infer<typeof admission>;
const counters = z.object({ attempts: z.int().nonnegative(), seconds: z.int().nonnegative() });
const claim = z.object({
  digest: binding.shape.digest,
  grant: binding.shape.grant,
  tenant: binding.shape.tenant,
});
const ttl = 35 * 86400;
const same = (a: Binding, b: Binding) =>
  a.run === b.run &&
  a.digest === b.digest &&
  a.grant === b.grant &&
  a.tenant === b.tenant &&
  a.deadline === b.deadline &&
  a.seconds === b.seconds;

function blocked(state: State, now: number) {
  return (
    state.paused ||
    state.incident ||
    state.active.some((l) => l.stage === "uncertain" || (l.stage !== "reserved" && l.deadline <= now))
  );
}

export class Ledger {
  private readonly db: Store;
  private readonly monthly: number;

  constructor(db: Store, monthly: number, headroomCents: number) {
    if (!Number.isInteger(monthly) || monthly < 1 || monthly > 1000) throw Error();
    this.db = db;
    this.monthly = Math.min(monthly, launchLimit(headroomCents));
  }

  // Each retry recomputes all changes from a new read. No provisioning or
  // other external side effects inside this callback.
  private async edit<T>(
    signal: AbortSignal,
    operation: (state: State, changes: Change[], now: number) => Promise<T> | T,
  ): Promise<T> {
    for (let attempt = 0; attempt < 5; attempt++) {
      signal.throwIfAborted();
      const record = await this.db.read("admission", signal);
      const state: State = record
        ? admission.parse(record.value)
        : { paused: false, incident: false, active: [], sweepUntil: 0, scanning: false };
      const before = JSON.stringify(state);
      const changes: Change[] = [];
      const result = await operation(state, changes, Date.now());
      signal.throwIfAborted();
      // A denial or duplicate needs no write. This optimization cannot grant a
      // launch since every admission or claim changes the serialized lease.
      if (changes.length === 0 && before === JSON.stringify(state)) return result;
      changes.push({ id: "admission", etag: record?.etag, value: state });
      if (await this.db.commit(changes, signal)) return result;
    }
    throw Error();
  }

  // A repeated pause must advance the ETag even during an incident. This
  // fences an in-flight resume that has already begun inspecting inventory.
  async pause(signal: AbortSignal) {
    for (let attempt = 0; attempt < 5; attempt++) {
      const row = await this.db.read("admission", signal);
      const current = row
        ? admission.parse(row.value)
        : { incident: false, active: [], sweepUntil: 0, scanning: false };
      signal.throwIfAborted();
      if (
        await this.db.commit(
          [{ id: "admission", etag: row?.etag, value: { ...current, paused: true } }],
          signal,
        )
      )
        return;
    }
    throw Error();
  }

  async resume(signal: AbortSignal, verifyEmpty: () => Promise<boolean>) {
    const row = await this.db.read("admission", signal);
    if (!row?.etag || !this.monthly) throw Error();
    const current = admission.parse(row.value);
    if (
      !current.paused ||
      current.scanning ||
      current.incident ||
      current.active.length ||
      !(await verifyEmpty())
    )
      throw Error();
    signal.throwIfAborted();
    // Never retry a resume across any intervening admission update.
    if (
      !(await this.db.commit(
        [{ id: "admission", etag: row.etag, value: { ...current, paused: false } }],
        signal,
      ))
    )
      throw Error();
  }

  // Store day/month windows independently so a rollover never drops
  // concurrent reservations. Counter IDs contain only opaque references.
  private async charge(
    changes: Change[],
    b: Binding,
    time: number,
    seconds: number,
    reserve: boolean,
    signal: AbortSignal,
  ) {
    const day = new Date(time).toISOString().slice(0, 10);
    const month = day.slice(0, 7);
    const scopes: [string, number, number][] = [
      ["deployment", 100, this.monthly],
      ["tenant-" + b.tenant, 50, 500],
      ["grant-" + b.grant, 20, 100],
    ];
    const windows = scopes.flatMap(([prefix, daily, monthly]) => [
      { id: prefix + "-" + day, limit: daily },
      { id: prefix + "-" + month, limit: monthly },
    ]);
    const updates = await Promise.all(
      windows.map(async ({ id, limit }) => {
        // Expirations and the new reservation can touch the same counter.
        // Carry the original ETag and write each counter once per batch.
        const item = changes.find((c) => c.id === id) ?? (await this.db.read(id, signal));
        if (!item && seconds < 0) throw Error();
        const value = item ? counters.parse(item.value) : { attempts: 0, seconds: 0 };
        if (reserve) value.attempts++;
        value.seconds += seconds;
        if (value.seconds < 0) throw Error();
        if (reserve && (value.attempts > limit || value.seconds > limit * allowance)) return;
        return { id, etag: item?.etag, value: { ...value, ttl } };
      }),
    );
    if (!updates.every((v) => v !== undefined)) return false;
    for (const update of updates) {
      const index = changes.findIndex((c) => c.id === update.id);
      if (index < 0) changes.push(update);
      else changes[index] = update;
    }
    return true;
  }

  // Only an unclaimed reservation proves no create was possible. Its charge
  // ends at the signed deadline regardless of when the next request arrives.
  // Preserve the immutable run claim. A concurrent launch changes admission's
  // ETag and forces a fresh stage check before any refund can commit.
  private async expire(state: State, changes: Change[], now: number, signal: AbortSignal) {
    for (const active of state.active) {
      if (active.stage !== "reserved" || active.deadline > now) continue;
      if (active.guest || active.deleted) throw Error();
      const spent = Math.max(1, Math.ceil((active.deadline - active.started) / 1000));
      if (!(await this.charge(changes, active, active.started, spent - allowance, false, signal)))
        throw Error();
    }
    state.active = state.active.filter((l) => l.stage !== "reserved" || l.deadline > now);
  }

  async reserve(b: Binding, signal: AbortSignal): Promise<Reply> {
    return this.edit<Reply>(signal, async (state, changes, now) => {
      if (b.deadline <= now || b.deadline > now + timeout) throw Error();
      if (state.paused || state.scanning || state.incident) return { status: "unavailable" };
      await this.expire(state, changes, now, signal);
      const id = "run-" + b.run;
      const live = state.active.find((l) => l.run === b.run);
      const existing = live ? undefined : await this.db.read(id, signal);
      if (existing || live) {
        const prior = live ?? claim.parse(existing?.value);
        if (prior.digest !== b.digest || prior.grant !== b.grant || prior.tenant !== b.tenant)
          return { status: "conflict" };
        return { status: live ? "pending" : "closed" };
      }
      if (blocked(state, now)) return { status: "unavailable" };
      if (
        state.active.length >= 4 ||
        state.active.some((l) => l.grant === b.grant) ||
        state.active.filter((l) => l.tenant === b.tenant).length >= 2
      )
        return { status: "quota" };
      if (!(await this.charge(changes, b, now, allowance, true, signal))) return { status: "quota" };
      changes.push({ id, value: { ...claim.parse(b), ttl } });
      state.active.push({ ...b, started: now, stage: "reserved" });
      return { status: "reserved" };
    });
  }

  async launch(b: Binding, signal: AbortSignal) {
    return this.edit(signal, async (state, changes, now) => {
      await this.expire(state, changes, now, signal);
      const active = state.active.find((l) => same(l, b));
      if (!active || active.stage !== "reserved" || state.scanning || blocked(state, now)) return false;
      active.stage = "creating";
      return true;
    });
  }

  async acknowledged(b: Binding, guest: string, signal: AbortSignal) {
    return this.edit(signal, (state, _changes, now) => {
      const active = state.active.find((l) => same(l, b));
      if (!active || active.stage !== "creating") throw Error();
      active.guest = guest;
      active.stage = "running";
      return !blocked(state, now);
    });
  }

  // A missing create acknowledgment quarantines the deployment. Neither an
  // empty list nor the passage of time is enough to restore admission.
  async quarantine(b: Binding, guest: string | undefined, signal: AbortSignal) {
    await this.edit(signal, (state) => {
      const active = state.active.find((l) => same(l, b));
      if (active) {
        if (guest && active.guest && active.guest !== guest) throw Error();
        active.stage = "uncertain";
        if (guest) active.guest = guest;
      }
    });
  }

  // Record the provider acknowledgment independently from the subsequent
  // absence check. A verifier retry must never depend on a second DELETE.
  async deleted(b: Binding, id: string, signal: AbortSignal) {
    await this.edit(signal, (state) => {
      const active = state.active.find((l) => same(l, b));
      if (!active || active.stage === "reserved" || (active.guest && active.guest !== id)) throw Error();
      active.guest = id;
      active.deleted = true;
    });
  }

  async close(b: Binding, reason: "cancel" | "rejected" | "deleted", signal: AbortSignal) {
    await this.edit(signal, async (state, changes, now) => {
      const active = state.active.find((l) => same(l, b));
      if (!active || (reason === "cancel" && active.stage !== "reserved")) return;
      // Keep the attempt charged. Refund only verified pre-create headroom.
      // After create we retain the full allowance and charge any overrun.
      const end = reason === "cancel" ? Math.min(now, active.deadline) : now;
      const actual = Math.max(1, Math.ceil((end - active.started) / 1000));
      const delta = reason === "deleted" ? Math.max(0, actual - allowance) : actual - allowance;
      if (delta) {
        if (!(await this.charge(changes, b, delta < 0 ? active.started : now, delta, false, signal)))
          throw Error();
      }
      state.active = state.active.filter((l) => l !== active);
    });
  }

  async sweep(deadline: number, signal: AbortSignal) {
    return this.edit(signal, (state, _changes, now) => {
      // A signed job can be consumed once, including after the sweep
      // finishes. Serialize inventory with new creates to avoid orphan races.
      if (deadline <= now || deadline <= state.sweepUntil || (state.scanning && state.sweepUntil > now))
        throw Error();
      state.sweepUntil = deadline;
      state.scanning = true;
      return state.active;
    });
  }

  async finishSweep(deadline: number, incident: boolean, signal: AbortSignal) {
    await this.edit(signal, (state) => {
      if (state.sweepUntil !== deadline || !state.scanning) throw Error();
      state.incident = incident;
      state.scanning = false;
    });
  }
}
