import type { WorkerEntrypoint } from "cloudflare:workers";
import type { Signals } from "@m365mcp/broker/src/signals.ts";
import type { Grant } from "@m365mcp/broker/src/oauth.ts";
import { bridge, program } from "./bridge.ts";
import { PROGRAM_SEAL } from "./program-version.ts";
import { disposeRPC } from "./program-rpc.ts";

export type ProgramEnv = { LOADER?: WorkerLoader; PROGRAMS_VERIFIED?: string; PROGRAMS_MONTHLY_LIMIT?: string };
export type ProgramResult = ReturnType<ReturnType<typeof bridge>["result"]>;
export type Programs = ReturnType<typeof programs>;

// Distinguish a trusted interpreter trap internally. Public callers see only a generic failure.
export class ProgramFuelExhausted extends Error {}

interface Guest extends WorkerEntrypoint {
  run(read: (value: string) => Promise<string>, source: string): Promise<string>;
}

export function programs(storage: Pick<DurableObjectStorage, "sql" | "sync">, env: ProgramEnv,
  guestModules: () => WorkerLoaderWorkerCode["modules"], signals?: Pick<Signals, "count">) {
  const { sql } = storage;
  const { LOADER, PROGRAMS_VERIFIED, PROGRAMS_MONTHLY_LIMIT } = env;
  const enabled = typeof LOADER?.load === "function" && PROGRAMS_VERIFIED === PROGRAM_SEAL &&
    typeof PROGRAMS_MONTHLY_LIMIT === "string" && /^(?:[1-9]\d{0,2}|1000)$/.test(PROGRAMS_MONTHLY_LIMIT);
  if (enabled) sql.exec("CREATE TABLE IF NOT EXISTS program_budget(id INTEGER PRIMARY KEY, month TEXT, used INTEGER)");
  let active: { controller: AbortController; deadline: number } | undefined;

  return {
    enabled,
    async run(grant: Grant, input: unknown, signal: AbortSignal): Promise<ProgramResult> {
      if (!enabled || signal.aborted) {
        signals?.count("guest_denied");
        throw Error();
      }
      const parsed = program.safeParse(input);
      if (!parsed.success) {
        signals?.count("guest_denied");
        throw Error();
      }
      const { code } = parsed.data;
      if (active) {
        if (Date.now() >= active.deadline) active.controller.abort();
        signals?.count("guest_limit");
        throw Error();
      }
      const controller = new AbortController();
      const deadline = Date.now() + 5000;
      const run = bridge(grant, controller, deadline);
      run.recheck();
      // One deployment-wide UTC allowance. Never refund failed launches or reset on clock rollback.
      const [reserved] = sql.exec(`INSERT INTO program_budget VALUES (1, ?, 1)
        ON CONFLICT(id) DO UPDATE SET month=excluded.month, used=CASE WHEN month<excluded.month THEN 1 ELSE used+1 END
        WHERE month<excluded.month OR (month=excluded.month AND used<?) RETURNING used`,
        new Date().toISOString().slice(0, 7), Number(PROGRAMS_MONTHLY_LIMIT));
      if (!reserved) {
        signals?.count("guest_limit");
        throw Error();
      }
      active = { controller, deadline };
      const stop = () => controller.abort();
      signal.addEventListener("abort", stop, { once: true });
      const timer = setTimeout(stop, deadline - Date.now());
      let worker: WorkerStub | undefined;
      let guest: Fetcher<Guest> | undefined;
      let call: Promise<string> | undefined;
      let result: unknown;
      try {
        const confirmation = storage.sync();
        const canceled = new Promise<never>((_, reject) => {
          const cancel = () => reject(Error());
          if (controller.signal.aborted) cancel();
          else controller.signal.addEventListener("abort", cancel, { once: true });
        });
        await Promise.race([confirmation, canceled]);
        run.recheck();
        const limits = { cpuMs: 50, subRequests: 10 };
        signals?.count("guest_start");
        worker = LOADER.load({
          compatibilityDate: "2026-12-17",
          compatibilityFlags: ["rpc_dispose_cancels_call", "enable_abortsignal_rpc",
            "disallow_importable_env", "no_nodejs_compat", "no_nodejs_compat_v2"],
          globalOutbound: null, env: {}, limits,
          mainModule: "main.js", modules: guestModules(),
        });
        guest = worker.getEntrypoint<Guest>(undefined, { limits });
        call = guest.run(run.read, code);
        result = await Promise.race([call, canceled]);
        if (result === "fuel") {
          run.recheck();
          throw new ProgramFuelExhausted();
        }
        if (result === "") throw Error();
        return run.result(result);
      } catch (error) {
        signals?.count(error instanceof ProgramFuelExhausted ? "guest_limit" : "guest_failed");
        throw error instanceof ProgramFuelExhausted ? error : Error();
      } finally {
        stop();
        clearTimeout(timer);
        signal.removeEventListener("abort", stop);
        try {
          disposeRPC(call, result, guest, worker);
        } finally {
          active = undefined;
        }
      }
    },
  };
}
