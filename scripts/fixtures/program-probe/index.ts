import { PROGRAM_SEAL } from "../../../apps/m365/src/program-version.ts";
import { DurableObject } from "cloudflare:workers";
import { Buffer } from "node:buffer";
import { createHash, timingSafeEqual } from "node:crypto";
import { rights } from "@m365mcp/graph/src/mail.ts";
import type { GraphGrant } from "@m365mcp/graph/src/transport.ts";
import { guestModules } from "../../../apps/m365/src/guest-modules.ts";
import { programs, ProgramFuelExhausted } from "../../../apps/m365/src/loader.ts";
import { programRight } from "../../../apps/m365/src/program-policy.ts";
import { emptyBody, metadataURL, reachable } from "./controls.ts";
import { simulatedReads } from "./reads.ts";

type Env = {
  PROBE: DurableObjectNamespace<ProgramProbe>;
  PROBE_ORIGIN?: string;
  PROBE_SHA256?: string;
  PROBE_METADATA_ORIGIN?: string;
};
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
    const length = request.headers.get("content-length");
    if (request.method !== "POST" || (length !== null && length !== "0") ||
        request.headers.has("content-encoding") || request.headers.has("transfer-encoding") ||
        typeof origin !== "string" || !origin.startsWith("https://") || new URL(request.url).origin !== origin ||
        request.url !== origin + "/probe" || request.headers.has("origin") || !authorized(bearer, digest) ||
        !await emptyBody(request.body)) {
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

// Only this fixture's first native wrapper can attempt the same anonymous
// metadata GET as the positive control. Nothing enters the interpreter.
const nativeCanary = `
  import Guest from "./trusted.js";
  import target from "./target.txt";
  export default class extends Guest {
    async run(read, source) {
      if (globalThis.nativeMarker || Object.keys(this.env).length) throw Error();
      globalThis.nativeMarker = true;
      if (!target) return super.run(read, source);
      let denied = false;
      const deadline = Date.now() + 2500;
      const signal = AbortSignal.timeout(2500);
      try {
        const response = await fetch(target, { method: "GET", redirect: "manual", signal });
        void response.body?.cancel().catch(() => {});
      } catch (error) {
        denied = !signal.aborted && Date.now() < deadline && error instanceof Error &&
          error.message.startsWith("This worker is not permitted to access the internet via global functions like fetch()");
      }
      const result = await super.run(read, source);
      return denied && result === '{"data":true}' ? '{"data":"denied"}' : result;
    }
  }
`;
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

    const target = metadataURL(this.env.PROBE_METADATA_ORIGIN);
    const metadataReachable = await reachable(target);
    let attempts = 0;
    const LOADER: WorkerLoader = {
      get() { throw Error(); },
      load: code => {
        if (++attempts > 7 || code.globalOutbound !== null) throw Error();
        if (attempts <= 2) {
          const main = code.modules[code.mainModule];
          if (typeof main !== "string") throw Error();
          const modules = {
            ...code.modules, "trusted.js": main, [code.mainModule]: nativeCanary,
            "target.txt": { text: attempts === 1 && metadataReachable ? target : "" },
          };
          return this.env.LOADER.load({ ...code, modules });
        }
        return this.env.LOADER.load(code);
      },
    };
    const mail = simulatedReads();
    const reads = mail.calls;
    const config = { LOADER, PROGRAMS_VERIFIED: PROGRAM_SEAL, PROGRAMS_MONTHLY_LIMIT: "7" };
    const disabled = !programs(storage, { ...config, LOADER: undefined }, mail, guestModules).enabled &&
      !programs(storage, { ...config, PROGRAMS_VERIFIED: undefined }, mail, guestModules).enabled &&
      !programs(storage, { ...config, PROGRAMS_VERIFIED: "true" }, mail, guestModules).enabled &&
      !programs(storage, { ...config, PROGRAMS_MONTHLY_LIMIT: "0" }, mail, guestModules).enabled;
    const runner = programs(storage, config, mail, guestModules);
    const run = (code: string, signal = new AbortController().signal) =>
      runner.run(grant, { rev: grant.rev, code, reads: ["mail.unread"] }, signal);
    const fresh = () => run(isolated).then(result => result.data, () => false);
    const observed = await fresh();
    const egressDenied = metadataReachable && observed === "denied";
    const first = observed === true || egressDenied;
    const second = await fresh() === true;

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
    let fuelTimely = true;
    async function exhausted(body: string) {
      const start = Date.now();
      const trapped = await run(`let n = 0; try { ${body} } catch {} ${page} return {data:n};`)
        .then(() => false, error => error instanceof ProgramFuelExhausted);
      const elapsed = Date.now() - start;
      fuelTimely &&= trapped && elapsed >= 0 && elapsed < 2500;
      return trapped;
    }
    const fuel = await exhausted(work(20000));
    const resumed = reads.length;
    const asyncFuel = await exhausted(work(6000) + page + work(6000)) && reads.length === resumed + 1;
    const recovered = await run(`let n = 0; ${work(6000)} ${page} return {data:n};`).catch(() => undefined);
    const recovery = recovered?.coverage.complete === true && recovered.coverage.calls === 1;
    const control = recovered?.data === 17997000;
    return Response.json({
      disabled, first, second, metadataReachable, egressDenied, cancellation, deadline, fuel, asyncFuel, fuelTimely, recovery, control,
      attempts: attempts === 7, reads: reads.length === 4 && reads.every(call => call.signal?.aborted),
    }, { headers });
  }
}
