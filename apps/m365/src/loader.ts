import type { WorkerEntrypoint } from "cloudflare:workers";
import type { Signals } from "@m365mcp/broker/src/signals.ts";
import type { z } from "zod";
import { GraphError } from "@m365mcp/graph/src/mail.ts";
import type { GraphGrant, MailReader } from "@m365mcp/graph/src/transport.ts";
import { bridge, program } from "./bridge.ts";
import { PROGRAM_SEAL } from "./program-version.ts";
import { disposeRPC } from "./program-rpc.ts";
import { programAccess, type ProgramSelection } from "./program-policy.ts";

export type ProgramEnv = { LOADER?: WorkerLoader; PROGRAMS_VERIFIED?: string; PROGRAMS_MONTHLY_LIMIT?: string };
export type ProgramInput = z.infer<typeof program>;
export type ProgramResult = ReturnType<ReturnType<typeof bridge>["result"]>;
export type Programs = ReturnType<typeof programs>;

// Distinguish a trusted interpreter trap internally. Public callers still get "unavailable".
export class ProgramFuelExhausted extends GraphError {
  constructor() { super("unavailable"); }
}

interface Guest extends WorkerEntrypoint {
  run(read: (value: string) => Promise<string>, source: string): Promise<string>;
}

export function programs(storage: Pick<DurableObjectStorage, "sql" | "sync">, env: ProgramEnv, mail: Pick<MailReader, "read" | "pageExpiry">,
  guestModules: () => WorkerLoaderWorkerCode["modules"], signals?: Pick<Signals, "count">, selected?: ProgramSelection) {
  const access = programAccess(selected?.programReads, selected?.reads);
  const { sql } = storage;
  const { LOADER, PROGRAMS_VERIFIED, PROGRAMS_MONTHLY_LIMIT } = env;
  const enabled = typeof LOADER?.load === "function" && PROGRAMS_VERIFIED === PROGRAM_SEAL &&
    typeof PROGRAMS_MONTHLY_LIMIT === "string" && /^(?:[1-9]\d{0,2}|1000)$/.test(PROGRAMS_MONTHLY_LIMIT);
  if (enabled) sql.exec("CREATE TABLE IF NOT EXISTS program_budget(id INTEGER PRIMARY KEY, month TEXT, used INTEGER)");
  let active: { lineage: string; controller: AbortController; deadline: number } | undefined;

  return {
    enabled,
    invalidate(lineage: string) {
      if (active?.lineage === lineage) active.controller.abort();
    },
    async run(grant: GraphGrant, input: ProgramInput, signal: AbortSignal): Promise<ProgramResult> {
      const allowed = access(grant);
      if (!enabled || !allowed.size || signal.aborted) {
        signals?.count("guest_denied");
        throw new GraphError("unavailable");
      }
      const parsed = program.safeParse(input);
      if (!parsed.success || parsed.data.rev !== grant.rev || !parsed.data.reads.every(op => allowed.has(op))) {
        signals?.count("guest_denied");
        throw new GraphError("invalid_arguments");
      }
      const { code, reads } = parsed.data;
      if (active) {
        if (Date.now() >= active.deadline) active.controller.abort();
        signals?.count("guest_limit");
        throw new GraphError("throttled");
      }
      const controller = new AbortController();
      const deadline = Date.now() + 5000;
      const run = bridge(grant, mail, reads, controller, deadline, access);
      run.recheck();
      // One deployment-wide UTC allowance. Never refund failed launches or reset on clock rollback.
      const [reserved] = sql.exec(`INSERT INTO program_budget VALUES (1, ?, 1)
        ON CONFLICT(id) DO UPDATE SET month=excluded.month, used=CASE WHEN month<excluded.month THEN 1 ELSE used+1 END
        WHERE month<excluded.month OR (month=excluded.month AND used<?) RETURNING used`,
        new Date().toISOString().slice(0, 7), Number(PROGRAMS_MONTHLY_LIMIT));
      if (!reserved) {
        signals?.count("guest_limit");
        throw new GraphError("throttled");
      }
      active = { lineage: grant.lineage, controller, deadline };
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
          const cancel = () => reject(new GraphError("unavailable"));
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
        if (result === "") throw new GraphError("unavailable");
        return run.result(result);
      } catch (error) {
        signals?.count(error instanceof ProgramFuelExhausted ? "guest_limit" : "guest_failed");
        throw error instanceof GraphError ? error : new GraphError("unavailable");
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
