import { DurableObject } from "cloudflare:workers";
import { Buffer } from "node:buffer";
import { createHash, timingSafeEqual } from "node:crypto";
import { rights } from "@m365mcp/graph/src/mail.ts";
import type { GraphGrant } from "@m365mcp/graph/src/transport.ts";
import { programs } from "../../../apps/m365/src/loader.ts";
import { programRight } from "../../../apps/m365/src/program-policy.ts";
import { calculation, cpu, positiveControl } from "./cpu.ts";
import { simulatedReads } from "./reads.ts";

type Env = { PROBE: DurableObjectNamespace<ProgramProbe>; PROBE_ORIGIN?: string; PROBE_SHA256?: string };
const headers = { "Cache-Control": "no-store" };
const hex = /^[a-f0-9]{64}$/;

function authorized(bearer: unknown, digest: unknown): bearer is string {
  return typeof bearer === "string" && hex.test(bearer) && typeof digest === "string" && hex.test(digest) &&
    timingSafeEqual(createHash("sha256").update(bearer).digest(), Buffer.from(digest, "hex"));
}

export default {
  async fetch(request, env) {
    const { PROBE_ORIGIN: origin, PROBE_SHA256: digest } = env;
    const bearer = request.headers.get("authorization")?.match(/^Bearer ([a-f0-9]{64})$/)?.[1];
    if (request.method !== "POST" || (request.body && request.headers.get("content-length") !== "0") ||
        request.headers.has("content-encoding") || request.headers.has("transfer-encoding") ||
        typeof origin !== "string" || !origin.startsWith("https://") || new URL(request.url).origin !== origin ||
        request.url !== origin + "/probe" || request.headers.has("origin") || !authorized(bearer, digest)) {
      return new Response(null, { status: 404, headers });
    }
    try {
      return await env.PROBE.getByName("authority").run(bearer);
    } catch {
      return new Response(null, { status: 503, headers });
    }
  },
} satisfies ExportedHandler<Env>;

const grant: GraphGrant = {
  identity: { tid: "fixture", oid: "fixture" }, clientId: "fixture", lineage: "fixture",
  rev: "fixture", revision: 1, generation: 1, policyVersion: "fixture", rights: [...rights, programRight],
  recheck() {},
  dispatch() { throw Error(); },
};

const isolated = `
  const fresh = !globalThis.canary;
  globalThis.canary = true;
  let blocked = false;
  try { await fetch("https://blocked.invalid/"); }
  catch (error) { blocked = error.message.includes("not permitted to access the internet"); }
  let dynamic = false;
  try { dynamic = Function("return true")(); } catch {}
  return {data: fresh && blocked && !dynamic && typeof caches === "undefined" &&
    typeof console === "undefined" && typeof env === "undefined" && typeof process === "undefined"};
`;
const sleep = (ms: number) => new Promise(resolve => setTimeout(resolve, ms));

export class ProgramProbe extends DurableObject<Env & { LOADER: WorkerLoader }> {
  async run(bearer: string): Promise<Response> {
    if (!this.ctx.id.equals(this.env.PROBE.idFromName("authority")) ||
        !authorized(bearer, this.env.PROBE_SHA256)) return new Response(null, { status: 404, headers });
    const { storage } = this.ctx;
    const { sql } = storage;
    sql.exec("CREATE TABLE IF NOT EXISTS admission(id INTEGER PRIMARY KEY)");
    const [reserved] = sql.exec("INSERT OR IGNORE INTO admission VALUES (1) RETURNING id");
    if (!reserved) return new Response(null, { status: 409, headers });
    await storage.sync();
    if (!this.env.LOADER) return new Response(null, { status: 503, headers });

    let attempts = 0;
    let cpuCode: WorkerLoaderWorkerCode | undefined;
    const LOADER: WorkerLoader = {
      get() { throw Error(); },
      load: code => {
        if (++attempts > 7) throw Error();
        const source = code.modules["program.js"];
        if (typeof source === "string" && source.includes(calculation)) cpuCode = code;
        return this.env.LOADER.load(code);
      },
    };
    const mail = simulatedReads();
    const reads = mail.calls;
    const config = { LOADER, PROGRAMS_VERIFIED: "true", PROGRAMS_MONTHLY_LIMIT: "6" };
    const disabled = !programs(sql, { ...config, LOADER: undefined }, mail).enabled &&
      !programs(sql, { ...config, PROGRAMS_VERIFIED: undefined }, mail).enabled &&
      !programs(sql, { ...config, PROGRAMS_VERIFIED: "false" }, mail).enabled &&
      !programs(sql, { ...config, PROGRAMS_MONTHLY_LIMIT: "0" }, mail).enabled;
    const runner = programs(sql, config, mail);
    const run = (code: string, signal = new AbortController().signal) =>
      runner.run(grant, { rev: grant.rev, code, reads: ["mail.unread"] }, signal);
    const fresh = () => run(isolated).then(result => result.data === true, () => false);
    const first = await fresh();
    const second = await fresh();

    async function delayed(cancel: boolean) {
      const controller = new AbortController();
      const before = reads.length;
      const start = Date.now();
      const stopped = run(`
        await read("mail.unread", {});
        await new Promise(r => setTimeout(r, ${cancel ? 400 : 5300}));
        return {data: await read("mail.unread", {})};
      `, controller.signal).then(() => false, () => true);
      await sleep(200);
      const live = mail.live(before, start);
      const direct = await mail.direct();
      if (cancel) controller.abort();
      const failed = await stopped;
      const elapsed = Date.now() - start;
      await sleep(700);
      return !!live && failed && reads[before]?.signal?.aborted === true && reads.length === before + 1 && direct.items.length === 1 &&
        (cancel ? elapsed < 400 : elapsed >= 4900 && elapsed < 5300);
    }
    const cancellation = await delayed(true);
    const deadline = await delayed(false);
    const start = Date.now();
    const appRejectedEarly = await run(calculation).then(() => false, () => Date.now() - start < 2500);
    if (!cpuCode) return new Response(null, { status: 503, headers });
    const native = await cpu(LOADER, cpuCode);
    const recovered = await run(positiveControl).catch(() => undefined);
    const recovery = recovered?.coverage.complete === true && recovered.coverage.calls === 1;
    const control = recovered?.data === -657812715;
    return Response.json({
      disabled, first, second, cancellation, deadline, appRejectedEarly, ...native, recovery, control,
      attempts: attempts === 7, reads: reads.length === 3 && reads.every(call => call.signal?.aborted),
    }, { headers });
  }
}
