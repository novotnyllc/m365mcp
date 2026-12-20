import type { WorkerEntrypoint } from "cloudflare:workers";
import type { z } from "zod";
import { GraphError } from "@m365mcp/graph/src/mail.ts";
import type { GraphGrant, MailReader } from "@m365mcp/graph/src/transport.ts";
import { bridge, program } from "./bridge.ts";
import { canRun } from "./program-policy.ts";

export type ProgramEnv = { LOADER?: WorkerLoader; PROGRAMS_VERIFIED?: string; PROGRAMS_MONTHLY_LIMIT?: string };
export type ProgramInput = z.infer<typeof program>;
export type ProgramResult = ReturnType<ReturnType<typeof bridge>["result"]>;
export type Programs = ReturnType<typeof programs>;

interface Guest extends WorkerEntrypoint {
  run(read: (value: string) => Promise<string>): Promise<string>;
}

// Keep untrusted source in a separate module. Only primitive JSON strings cross either RPC boundary.
const main = `import { WorkerEntrypoint } from "cloudflare:workers";
for (const key of ["caches", "console", "process"]) {
  Object.defineProperty(globalThis, key, { value: undefined, configurable: false, writable: false });
}
const { parse, stringify } = JSON;
const { getPrototypeOf, prototype } = Object;
const { isArray } = Array;
const { isFinite } = Number;
function encode(value, limit) {
  const text = stringify(value, function (key, item) {
    if (this[key] !== item || typeof item === "number" && !isFinite(item) ||
        item !== null && typeof item === "object" && !isArray(item) &&
        getPrototypeOf(item) !== prototype && getPrototypeOf(item) !== null ||
        !["number", "boolean", "string", "object"].includes(typeof item)) throw Error();
    return item;
  });
  if (text.length > limit) throw Error();
  return text;
}
export default class extends WorkerEntrypoint {
  async run(capability) {
    try {
      const { default: execute } = await import("./program.js");
      let calls = 0;
      const read = async (op, args, cursor) => {
        // Let the host revoke on the ninth attempt without flooding RPC.
        if (++calls > 9) throw Error();
        const input = { op, args, ...(cursor === undefined ? {} : { cursor }) };
        return parse(await capability(encode(input, 4096)));
      };
      return encode(await execute(read), 12288);
    } catch {
      return "";
    }
  }
}`;

function dispose(value: unknown) {
  if (value && (typeof value === "object" || typeof value === "function") &&
      Symbol.dispose in value) {
    const release = value[Symbol.dispose];
    if (typeof release === "function") release.call(value);
  }
}

export function programs(sql: SqlStorage, env: ProgramEnv, mail: Pick<MailReader, "read">) {
  const { LOADER, PROGRAMS_VERIFIED, PROGRAMS_MONTHLY_LIMIT } = env;
  const enabled = !!LOADER && PROGRAMS_VERIFIED === "true" && typeof PROGRAMS_MONTHLY_LIMIT === "string" &&
    /^(?:[1-9]\d{0,2}|1000)$/.test(PROGRAMS_MONTHLY_LIMIT);
  if (enabled) sql.exec("CREATE TABLE IF NOT EXISTS program_budget(id INTEGER PRIMARY KEY, month TEXT, used INTEGER)");
  let active: { lineage: string; controller: AbortController; deadline: number } | undefined;

  return {
    enabled,
    invalidate(lineage: string) {
      if (active?.lineage === lineage) active.controller.abort();
    },
    async run(grant: GraphGrant, input: ProgramInput, signal: AbortSignal): Promise<ProgramResult> {
      if (!enabled || !canRun(grant) || signal.aborted) throw new GraphError("unavailable");
      const parsed = program.safeParse(input);
      if (!parsed.success || parsed.data.rev !== grant.rev) throw new GraphError("invalid_arguments");
      const { code, reads } = parsed.data;
      if (active) {
        if (Date.now() >= active.deadline) active.controller.abort();
        throw new GraphError("throttled");
      }
      const controller = new AbortController();
      const deadline = Date.now() + 5000;
      const run = bridge(grant, mail, reads, controller, deadline);
      run.recheck();
      // One deployment-wide UTC allowance. Never refund failed launches or reset on clock rollback.
      const [reserved] = sql.exec(`INSERT INTO program_budget VALUES (1, ?, 1)
        ON CONFLICT(id) DO UPDATE SET month=excluded.month, used=CASE WHEN month<excluded.month THEN 1 ELSE used+1 END
        WHERE month<excluded.month OR (month=excluded.month AND used<?) RETURNING used`,
        new Date().toISOString().slice(0, 7), Number(PROGRAMS_MONTHLY_LIMIT));
      if (!reserved) throw new GraphError("throttled");
      active = { lineage: grant.lineage, controller, deadline };
      const stop = () => controller.abort();
      signal.addEventListener("abort", stop, { once: true });
      const timer = setTimeout(stop, deadline - Date.now());
      let call: Promise<string> | undefined;
      let result: unknown;
      try {
        const limits = { cpuMs: 50, subRequests: 10 };
        const worker = LOADER.load({
          compatibilityDate: "2026-12-17",
          compatibilityFlags: ["rpc_dispose_cancels_call", "enable_abortsignal_rpc",
            "disallow_importable_env", "no_nodejs_compat", "no_nodejs_compat_v2"],
          globalOutbound: null, env: {}, limits,
          mainModule: "main.js", modules: {
            "main.js": main, "program.js": "export default async function(read) {\n" + code + "\n}",
          },
        });
        call = worker.getEntrypoint<Guest>(undefined, { limits }).run(run.read);
        const canceled = new Promise<never>((_, reject) => {
          const cancel = () => reject(new GraphError("unavailable"));
          if (controller.signal.aborted) cancel();
          else controller.signal.addEventListener("abort", cancel, { once: true });
        });
        result = await Promise.race([call, canceled]);
        return run.result(result);
      } catch (error) {
        throw error instanceof GraphError ? error : new GraphError("unavailable");
      } finally {
        stop();
        clearTimeout(timer);
        signal.removeEventListener("abort", stop);
        try {
          dispose(call);
          dispose(result);
        } finally {
          active = undefined;
        }
      }
    },
  };
}
