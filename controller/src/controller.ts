import {
  allowance,
  binding,
  launch,
  mac,
  maxRequest,
  maxResult,
  parseJson,
  planDigest,
  projections,
  reconcile,
  timeout,
  validateResult,
  verify,
  type Binding,
  type Plan,
  type Purpose,
  type Reply,
} from "../../sidecar/src/analysis-wire.ts";
import { accountingTimeout, deleteTimeout } from "../../sidecar/src/analysis-cost.ts";
import type { Ledger } from "./ledger.ts";
import { ConfigurationError, OwnershipError, type Sandbox } from "./sandbox.ts";

interface Settings {
  origin: string;
  key: Buffer;
  cleanupKey: Buffer;
  enabled: boolean;
}

function frame(program: string, inputs: object) {
  const data = Buffer.from(JSON.stringify({ program, inputs }));
  if (data.length > maxRequest) throw Error();
  const header = Buffer.alloc(4);
  header.writeUInt32BE(data.length);
  return Buffer.concat([header, data]);
}

function result(plan: Plan, bytes: Uint8Array) {
  if (
    bytes.length < 4 ||
    bytes.length > maxResult + 4 ||
    new DataView(bytes.buffer, bytes.byteOffset, 4).getUint32(0) !== bytes.length - 4
  )
    throw Error();
  const text = new TextDecoder("utf-8", { fatal: true }).decode(bytes.subarray(4));
  return validateResult(plan, parseJson(text));
}

export function controller(
  config: Settings,
  ledger: Ledger,
  sandbox: Sandbox,
  log: (line: string) => void = console.log,
) {
  if (config.key.equals(config.cleanupKey)) throw Error();
  function audit(run: string | undefined, stage: string, started: number, outcome: string) {
    log(JSON.stringify({ run, stage, ms: Date.now() - started, outcome }));
  }
  async function dispose(b: Binding, id: string | undefined, signal: AbortSignal, acknowledged = false) {
    if (!id) throw Error();
    await sandbox.remove(id, signal, {
      run: b.run,
      acknowledged,
      record: () => ledger.deleted(b, id, signal),
    });
  }
  async function execute(b: Binding, plan: Plan, input: Buffer, signal: AbortSignal): Promise<Reply> {
    if (!(await ledger.launch(b, signal))) {
      await ledger.close(b, "cancel", signal);
      return { status: "unavailable" };
    }
    const started = Date.now();
    audit(b.run, "launch", started, "claimed");
    let guest: string | undefined;
    let rejected = false;
    let disputed = false;
    let response: Reply = { status: "unavailable" };
    try {
      // No SDK call occurs before a durable, single-use claim.
      if (signal.aborted || Date.now() >= b.deadline) {
        rejected = true;
        throw Error();
      }
      try {
        guest = await sandbox.create(b.run, signal);
      } catch (e) {
        rejected = e instanceof ConfigurationError;
        throw e;
      }
      audit(b.run, "create", started, "acknowledged");
      if (!(await ledger.acknowledged(b, guest, signal))) throw Error();
      signal.throwIfAborted();
      const ready = Date.now();
      const output = await sandbox.run(guest, b.run, input, signal, b.deadline);
      response = { status: "complete", result: result(plan, output) };
      audit(b.run, "exec", ready, "validated");
    } catch (e) {
      disputed = e instanceof OwnershipError;
      response = { status: e instanceof ConfigurationError ? "configuration" : "unavailable" };
      audit(b.run, "execution", started, response.status);
    } finally {
      // Disconnect, timeout and ambiguous exec do not shorten cleanup.
      const deleting = Date.now();
      try {
        // A conflicting poll invalidates authority to delete even an ID
        // acknowledged earlier. Retain that ID only for reconciliation.
        if (!rejected) await dispose(b, disputed ? undefined : guest, AbortSignal.timeout(deleteTimeout));
        await ledger.close(b, rejected ? "rejected" : "deleted", AbortSignal.timeout(accountingTimeout));
        audit(b.run, "cleanup", deleting, guest ? "deleted" : "not-created");
      } catch {
        response = { status: "unavailable" };
        audit(b.run, "cleanup", deleting, "unresolved");
        await ledger.quarantine(b, guest, AbortSignal.timeout(accountingTimeout));
      }
    }
    signal.throwIfAborted();
    return response;
  }

  async function sweep(deadline: number, signal: AbortSignal): Promise<Reply> {
    const now = Date.now();
    const leases = await ledger.sweep(deadline, signal);
    let clean = true;
    try {
      const inventory = await sandbox.inventory(signal);
      if (
        inventory.some(
          (g) =>
            !leases.some((l) => l.stage !== "reserved" && l.run === g.run && (!l.guest || l.guest === g.id)),
        )
      )
        clean = false;
      for (const l of leases) {
        if (l.stage === "reserved") {
          if (l.deadline <= now) await ledger.close(l, "cancel", signal);
          continue;
        }
        if (l.stage !== "uncertain" && now - l.started < allowance * 1000) continue;
        audit(l.run, "lease", l.started, "overdue");
        // Reject an ID that now belongs to a different or unlabeled run.
        // A prior durable 204 permits verification while the guest is absent.
        const guests = inventory.filter((g) => g.run === l.run || g.id === l.guest);
        // Only the original, acknowledged ID or a unique, recovered label
        // can establish which resource belongs to this run.
        const id = l.guest ?? guests[0]?.id;
        if (
          !id ||
          (!l.deleted && guests.length !== 1) ||
          guests.length > 1 ||
          guests.some((g) => g.id !== id || g.run !== l.run)
        ) {
          clean = false;
          continue;
        }
        try {
          if (!l.guest) {
            if (l.deleted) throw Error();
            await ledger.quarantine(l, id, signal);
          }
          await dispose(l, id, signal, l.deleted);
          await ledger.close(l, "deleted", signal);
          audit(l.run, "cleanup", now, "reconciled");
        } catch {
          clean = false;
        }
      }
    } catch {
      clean = false;
    }
    await ledger.finishSweep(deadline, !clean, signal);
    return { status: clean ? "reconciled" : "unavailable" };
  }

  async function processRequest(purpose: Purpose, raw: unknown, abort: AbortSignal): Promise<Reply> {
    if (purpose === "reconcile") {
      const { deadline } = reconcile.parse(raw);
      const remaining = deadline - Date.now();
      if (remaining <= 0 || remaining > 35_000) throw Error();
      return sweep(deadline, AbortSignal.any([abort, AbortSignal.timeout(remaining)]));
    }
    const run = purpose === "launch" ? launch.parse(raw) : undefined;
    const request = run ?? binding.parse(raw);
    const remaining = request.deadline - Date.now();
    if (remaining <= 0 || remaining > timeout) throw Error();
    const signal = AbortSignal.any([abort, AbortSignal.timeout(remaining)]);
    if (purpose === "cancel") {
      await ledger.close(request, "cancel", signal);
      return { status: "closed" };
    }
    if (!config.enabled) return { status: "unavailable" };
    if (purpose === "reserve") return ledger.reserve(request, signal);
    if (!run) throw Error();
    const { plan, inputs, ...b } = run;
    verify(planDigest(config.key, plan), b.digest);
    return execute(b, plan, frame(plan.program, projections(plan, inputs)), signal);
  }

  // Limit repeated signed requests before touching storage. An admitted
  // launch, a cancellation and a cleanup pass have independent capacity.
  const quotas = {
    reserve: { window: 0, used: 0 },
    launch: { window: 0, used: 0 },
    cancel: { window: 0, used: 0 },
  };
  return async (purpose: Purpose, signature: string, body: string, abort: AbortSignal) => {
    const key = purpose === "reconcile" ? config.cleanupKey : config.key;
    verify(mac(key, purpose, config.origin, body), signature);
    const started = Date.now();
    let response: Reply;
    try {
      if (purpose !== "reconcile") {
        const quota = quotas[purpose];
        if (started >= quota.window) {
          quota.window = started + 60_000;
          quota.used = 0;
        }
        if (++quota.used > 60) throw Error();
      }
      response = await processRequest(purpose, parseJson(body), abort);
    } catch {
      response = { status: "unavailable" };
    }
    audit(undefined, purpose, started, response.status);
    const text = JSON.stringify(response);
    return { body: text, signature: mac(key, "response", signature, text) };
  };
}
