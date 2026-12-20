import { DurableObject } from "cloudflare:workers";
import { Buffer } from "node:buffer";
import { createHash, timingSafeEqual } from "node:crypto";
import { rights } from "@m365mcp/graph/src/mail.ts";
import type { GraphGrant } from "@m365mcp/graph/src/transport.ts";
import { guestModules } from "../../../apps/m365/src/guest-modules.ts";
import { programs, ProgramFuelExhausted } from "../../../apps/m365/src/loader.ts";
import { programRight } from "../../../apps/m365/src/program-policy.ts";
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
  return {data: fresh && typeof fetch === "undefined" && typeof WebAssembly === "undefined" &&
    typeof eval === "undefined" && typeof Function === "undefined" && typeof caches === "undefined" &&
    typeof console === "undefined" && typeof env === "undefined" && typeof process === "undefined"};
`;
const work = (n: 6000 | 20000) => `for (let i = 0; i < ${n}; i++) n = (n + i) | 0;`;
const page = 'if ((await read("mail.unread", {})).items.length !== 1) throw 0;';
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
    const LOADER: WorkerLoader = {
      get() { throw Error(); },
      load: code => {
        if (++attempts > 7) throw Error();
        return this.env.LOADER.load(code);
      },
    };
    const mail = simulatedReads();
    const reads = mail.calls;
    const config = { LOADER, PROGRAMS_VERIFIED: "true", PROGRAMS_MONTHLY_LIMIT: "7" };
    const disabled = !programs(sql, { ...config, LOADER: undefined }, mail, guestModules).enabled &&
      !programs(sql, { ...config, PROGRAMS_VERIFIED: undefined }, mail, guestModules).enabled &&
      !programs(sql, { ...config, PROGRAMS_VERIFIED: "false" }, mail, guestModules).enabled &&
      !programs(sql, { ...config, PROGRAMS_MONTHLY_LIMIT: "0" }, mail, guestModules).enabled;
    const runner = programs(sql, config, mail, guestModules);
    const run = (code: string, signal = new AbortController().signal) =>
      runner.run(grant, { rev: grant.rev, code, reads: ["mail.unread"] }, signal);
    const fresh = () => run(isolated).then(result => result.data === true, () => false);
    const first = await fresh();
    const second = await fresh();

    async function delayed(cancel: boolean) {
      const controller = new AbortController();
      const before = reads.length;
      const start = Date.now();
      mail.delayNext(cancel ? 400 : 5300);
      const stopped = run(`
        await read("mail.unread", {});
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
    const exhausted = (body: string) => run(`let n = 0; try { ${body} } catch {} ${page} return {data:n};`)
      .then(() => false, error => error instanceof ProgramFuelExhausted);
    const fuel = await exhausted(work(20000));
    const resumed = reads.length;
    const asyncFuel = await exhausted(work(6000) + page + work(6000)) && reads.length === resumed + 1;
    const recovered = await run(`let n = 0; ${work(6000)} ${page} return {data:n};`).catch(() => undefined);
    const recovery = recovered?.coverage.complete === true && recovered.coverage.calls === 1;
    const control = recovered?.data === 17997000;
    return Response.json({
      disabled, first, second, cancellation, deadline, fuel, asyncFuel, recovery, control,
      attempts: attempts === 7, reads: reads.length === 4 && reads.every(call => call.signal?.aborted),
    }, { headers });
  }
}
