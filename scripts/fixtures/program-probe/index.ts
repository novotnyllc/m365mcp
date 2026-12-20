import { DurableObject } from "cloudflare:workers";
import { Buffer } from "node:buffer";
import { createHash, timingSafeEqual } from "node:crypto";
import { rights } from "@m365mcp/graph/src/mail.ts";
import type { GraphGrant } from "@m365mcp/graph/src/transport.ts";
import { programs } from "../../../apps/m365/src/loader.ts";
import { calculation, cpu } from "./cpu.ts";
import { programRight } from "../../../apps/m365/src/program-policy.ts";

type Env = { PROBE: DurableObjectNamespace<ProgramProbe>; PROBE_ORIGIN?: string; PROBE_SHA256?: string };
const headers = { "Cache-Control": "no-store" };
const hex = /^[a-f0-9]{64}$/;

export default {
  async fetch(request, env) {
    const { PROBE_ORIGIN: origin, PROBE_SHA256: digest } = env;
    const bearer = request.headers.get("authorization")?.match(/^Bearer ([a-f0-9]{64})$/)?.[1];
    if (request.method !== "POST" || (request.body && request.headers.get("content-length") !== "0") ||
        request.headers.has("content-encoding") || request.headers.has("transfer-encoding") ||
        typeof origin !== "string" || !origin.startsWith("https://") || new URL(request.url).origin !== origin ||
        request.url !== origin + "/probe" ||
        request.headers.has("origin") || typeof digest !== "string" || !hex.test(digest) || !bearer ||
        !timingSafeEqual(createHash("sha256").update(bearer).digest(), Buffer.from(digest, "hex"))) {
      return new Response(null, { status: 404, headers });
    }
    try {
      return await env.PROBE.getByName("authority").run();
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

export class ProgramProbe extends DurableObject<{ LOADER: WorkerLoader }> {
  async run() {
    const { storage } = this.ctx;
    const { sql } = storage;
    sql.exec("CREATE TABLE IF NOT EXISTS admission(id INTEGER PRIMARY KEY)");
    const [reserved] = sql.exec("INSERT OR IGNORE INTO admission VALUES (1) RETURNING id");
    if (!reserved) return new Response(null, { status: 409, headers });
    await storage.sync();
    if (!this.env.LOADER) return new Response(null, { status: 503, headers });

    let attempts = 0;
    const LOADER: WorkerLoader = {
      get() { throw Error(); },
      load: code => {
        if (++attempts > 7) throw Error();
        return this.env.LOADER.load(code);
      },
    };
    const reads: AbortSignal[] = [];
    const mail = {
      async read(_grant: GraphGrant, op: string, _args: unknown, _cursor?: string, signal?: AbortSignal) {
        if (op !== "mail.unread") throw Error();
        if (signal) reads.push(signal);
        return { items: [{ id: "fixture" }], complete: true };
      },
    };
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
      const signal = reads[before];
      const live = signal && !signal.aborted;
      const direct = await mail.read(grant, "mail.unread", {});
      if (cancel) controller.abort();
      const failed = await stopped;
      const elapsed = Date.now() - start;
      await sleep(700);
      return !!live && failed && signal.aborted && reads.length === before + 1 && direct.items.length === 1 &&
        (cancel ? elapsed < 400 : elapsed >= 4900 && elapsed < 5300);
    }
    const cancellation = await delayed(true);
    const deadline = await delayed(false);
    const cpuStopped = await run(calculation + "return {data:n}").then(() => false, () => true);
    const native = await cpu(LOADER);
    const recovery = await run('return {data: (await read("mail.unread", {})).items.length}')
      .then(result => result.data === 1 && result.coverage.complete, () => false);
    return Response.json({
      disabled, first, second, cancellation, deadline, cpuStopped, ...native, recovery,
      attempts: attempts === 7, reads: reads.length === 3,
    }, { headers });
  }
}
