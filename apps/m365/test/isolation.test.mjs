import assert from "node:assert/strict";
import test from "node:test";
import { buildWorker } from "../../../scripts/guest.mjs";
import { Miniflare, convertV4MiniflareOptions, Response } from "miniflare";

const fixture = `
import { DurableObject } from "cloudflare:workers";
import { guestModules } from "../src/guest-modules.ts";
import { programs, ProgramFuelExhausted } from "../src/loader.ts";
import { programRight } from "../src/program-policy.ts";
import { rights } from "@m365mcp/graph/src/mail.ts";
import { MailReader } from "@m365mcp/graph/src/transport.ts";

export class Authority extends DurableObject {
  pages = new Map();
  reader = new MailReader(() => ({
    get: (_, id) => this.pages.get(id),
    put: (_, value, expires, recheck) => {
      recheck();
      const id = crypto.randomUUID();
      this.pages.set(id, value);
      return id;
    }
  }), this.ctx.storage.sql);
  runner = programs(this.ctx.storage.sql, this.env, this.reader, guestModules);
  async fetch(request) {
    const grant = {
      identity: { tid: "synthetic", oid: "test" }, clientId: "fixture", lineage: "one",
      generation: 1, revision: 1, rev: "rev", policyVersion: "v1", rights: [...rights, programRight],
      recheck() {},
      async dispatch(id, prepare) {
        if (renewal) await new Promise(r => setTimeout(r, renewal));
        if (id !== "mail.read") throw Error();
        return prepare("fixture")();
      },
    };
    const {input, direct, disconnect, revoke, renewal} = await request.json();
    if (direct) return Response.json(await this.reader.read(grant, "mail.unread", {}, direct.cursor));
    if (revoke) setTimeout(() => this.runner.invalidate(grant.lineage), 25);
    try {
      const result = await this.runner.run(grant, input, disconnect ? AbortSignal.timeout(25) : request.signal);
      return Response.json(result);
    } catch (e) {
      return Response.json({ error: e instanceof ProgramFuelExhausted ? "fuel" : e.code ?? "unknown" });
    }
  }
}
export default { fetch(request, env) { return env.DO.getByName("test").fetch(request); } };`;

async function setup(t, limit = "100") {
  const { modules } = await buildWorker({ stdin: { contents: fixture, resolveDir: import.meta.dirname } });
  const requests = [];
  const runtime = new Miniflare(convertV4MiniflareOptions({
    cf: false, host: "127.0.0.1", workers: [{
      name: "fixture", modules, compatibilityDate: "2026-12-17",
      compatibilityFlags: ["nodejs_compat", "fetch_redirect_error", "rpc_dispose_cancels_call", "enable_abortsignal_rpc", "request_signal_passthrough"],
      workerLoaders: { LOADER: {} }, durableObjects: { DO: { className: "Authority", useSQLite: true } },
      bindings: { PROGRAMS_VERIFIED: "true", PROGRAMS_MONTHLY_LIMIT: limit, CANARY: "private" },
      outboundService(request) {
        requests.push(request);
        const url = new URL(request.url);
        if (url.origin !== "https://graph.microsoft.com") return new Response("unexpected", { status: 403 });
        const last = url.searchParams.has("$skip");
        const message = (id, receivedDateTime) => ({
          id, conversationId: "TH", from: null, subject: "Mail", isRead: false, receivedDateTime,
        });
        return Response.json(last ? {
          value: [message("M2", "2026-12-14T00:00:00Z"), message("M3", "2026-12-13T23:59:59Z")],
        } : {
          value: [message("M1", "2026-12-18T00:00:00Z")], "@odata.nextLink": url.href + "&$skip=1",
        });
      },
    }],
  }));
  t.after(() => runtime.dispose());
  async function send(code, options = {}) {
    const input = { rev: "rev", code, reads: ["mail.unread"] };
    const response = await runtime.dispatchFetch("https://fixture.invalid/", {
      method: "POST", body: JSON.stringify({ input, ...options }),
    });
    assert.equal(response.status, 200);
    return response.json();
  }
  return { requests, send };
}

const count = `let cursor, n = 0;
do {
  const page = await read("mail.unread", {}, cursor);
  n += page.items.filter(m => m.receivedDateTime >= "2026-12-14" && m.receivedDateTime < "2026-12-21").length;
  cursor = page.cursor;
} while (cursor);
return { data: n };`;

test("workerd isolates guest globals and reports actual page coverage", async t => {
  const { requests, send } = await setup(t);
  const probe = `
    const prior = globalThis.canary;
    globalThis.canary = "private";
    let blocked = false;
    try { await fetch("https://blocked.invalid/"); } catch { blocked = true; }
    let dynamic = false;
    try { dynamic = Function("return true")(); } catch {}
    return { data: [blocked, dynamic, typeof caches, typeof console, typeof prior, typeof process, typeof env] };`;
  for (let i = 0; i < 2; i++) {
    assert.deepEqual((await send(probe)).data, [true, false, ...Array(5).fill("undefined")]);
  }
  assert.equal(requests.length, 0);
  const first = await send("", { direct: {} });
  const last = await send("", { direct: { cursor: first.cursor } });
  const week = [...first.items, ...last.items].filter(item => {
    const time = Date.parse(item.receivedDateTime);
    return Date.UTC(2026, 11, 14) <= time && time < Date.UTC(2026, 11, 21);
  });
  assert.deepEqual(week.map(item => item.id), ["M1", "M2"]);
  assert.deepEqual(await send(count), {
    data: week.length, coverage: { calls: 2, complete: true },
  });
  assert.deepEqual(await send('return {data:(await read("mail.unread", {})).items.length}'),
    { data: 1, coverage: { calls: 1, complete: false } });
  assert.equal(requests.length, 5);
});

test("workerd accepts only declared read requests and inert output", async t => {
  const { requests, send } = await setup(t);
  for (const code of [
    'return {data: await read("mail.send", {})}',
    'return {data: await read("mail.get", {id:"other"})}',
    'return {data: await read("mail.unread", {account:"other"})}',
    'return {data: await read("mail.unread", {x:"a".repeat(4100)})}',
    'return {data: read}', 'return {data: new Date()}', 'return {data: NaN}', 'return {data: undefined}',
    'return {data: "x".repeat(13000)}', 'return {data: "😀".repeat(4000)}',
    'return {data: Array.from({length:70}).reduce(v=>[v], 0)}',
    'return {data: "ok", coverage: {complete:true}}', 'return {}',
    'return {data: {}, proposal:{op:"mail.send",args:{},intentId:"a",rev:"other"}}',
    'throw new Error("private")',
  ]) {
    const result = await send(code);
    assert.deepEqual(result, { error: result.error });
    assert.ok(["too_large", "unavailable", "invalid_arguments"].includes(result.error), code);
  }
  const proposal = { op: "mail.send", args: {}, intentId: "a" };
  assert.deepEqual(await send('return {data:null,proposal:' + JSON.stringify(proposal) + '}'),
    { data: null, proposal, coverage: { calls: 0, complete: false } });
  assert.equal(requests.length, 0);
});

test("workerd reserves before launch, counts failures, and preserves direct reads", async t => {
  const { requests, send } = await setup(t, "2");
  const input = { code: count, reads: ["mail.unread"], rev: "rev" };
  for (const patch of [
    { rev: "old" }, { account: "other" }, { code: " " }, { code: "😀".repeat(3000) },
    { code: 'await import("node:process")' }, { code: '} export * from "node:process"; {' },
    { reads: ["mail.send"] }, { reads: [] },
    { reads: ["mail.unread", "mail.unread"] },
  ]) {
    assert.deepEqual(await send("", { input: { ...input, ...patch } }), { error: "invalid_arguments" });
  }
  assert.ok((await send("throw Error()")).error);
  assert.ok((await send('for (let i=0;i<9;i++) await read("mail.unread",{}); return {data:true}')).error);
  assert.equal(requests.length, 8);
  assert.deepEqual(await send(count), { error: "throttled" });
  assert.equal(requests.length, 8);
  assert.equal((await send("", { direct: {} })).items.length, 1);
});

test("workerd closes disconnected, revoked and overdue guests before delayed reads", async t => {
  const { requests, send } = await setup(t);
  const delayed = 'return {data:await read("mail.unread",{})}';
  for (const trigger of [{ disconnect: true }, { revoke: true }]) {
    assert.deepEqual(await send(delayed, { ...trigger, renewal: 100 }), { error: "unavailable" });
  }
  const started = Date.now();
  const pending = send(delayed, { renewal: 5300 });
  await new Promise(resolve => setTimeout(resolve, 175));
  assert.equal(requests.length, 0);
  assert.deepEqual(await send(count), { error: "throttled" });
  assert.equal((await send("", { direct: {} })).items.length, 1);
  assert.deepEqual(await pending, { error: "unavailable" });
  assert.ok(Date.now() - started >= 4900);
  await new Promise(resolve => setTimeout(resolve, 400));
  assert.equal(requests.length, 1);
  assert.equal((await send(count)).data, 2);
});

test("workerd suppresses abandoned and excessive concurrent requests awaiting renewal", async t => {
  const { requests, send } = await setup(t);
  for (const code of [
    'void read("mail.unread", {}).catch(()=>{}); return {data:1}',
    'await Promise.all([1,2,3].map(()=>read("mail.unread",{})));return {data:1}',
  ]) {
    assert.deepEqual(await send(code, { renewal: 100 }), { error: "unavailable" });
  }
  await new Promise(resolve => setTimeout(resolve, 150));
  assert.equal(requests.length, 0);
  assert.equal((await send(count)).data, 2);
});

test("workerd uses one terminal WASM budget for built-ins, serialization and async resumes", async t => {
  const { send, requests } = await setup(t);
  const part = "for (let i = 0; i < 6000; i++) n = (n + i) | 0;";
  const read = 'await read("mail.unread", {});';
  for (const code of [
    'return {data:"a".repeat(100000).toUpperCase().length}',
    'return {data:{get x(){let n=0;for(let i=0;i<20000;i++)n+=i;return n}}}',
    'try { let n=0; for(let i=0;i<20000;i++) n+=i; } catch {} ' + read + 'return {data:true}',
  ]) assert.deepEqual(await send(code), { error: "fuel" });
  assert.equal(requests.length, 0);
  assert.deepEqual(await send("let n=0;" + part + read + part + read + "return {data:n}"), { error: "fuel" });
  assert.equal(requests.length, 1);
  assert.equal((await send("let n=0;" + part + read + "return {data:n}")).data, 17997000);
  assert.equal(requests.length, 2);
});

test("workerd rejects stranded jobs and allocation failures without reporting a fuel trap", async t => {
  const { send, requests } = await setup(t);
  for (const code of [
    "await new Promise(()=>{}); return {data:1}",
    "for(let i=0;i<300;i++) await 1; return {data:1}",
    "return {data:new ArrayBuffer(5242880).byteLength}",
    'throw "fuel"', 'return "fuel"', 'return {data:eval("1")}',
    "return {data:read.constructor('return true')()}",
    "return {data:(async()=>{}).constructor('return true')()}",
    "return {data:(function*(){}).constructor('return true')()}",
    "return {data:(async function*(){}).constructor('return true')()}",
  ]) assert.deepEqual(await send(code), { error: "unavailable" }, code);
  assert.equal(requests.length, 0);
  assert.deepEqual((await send(`return {data:[typeof fetch,typeof setTimeout,typeof WebAssembly,
    typeof globalThis.eval,typeof Function,typeof navigator,typeof source,typeof queue]}`)).data, Array(8).fill("undefined"));
  assert.deepEqual(await send(`return {data:(await Promise.all([read("mail.unread",{}),read("mail.unread",{})])).length}`),
    { data: 2, coverage: { calls: 2, complete: false } });
  assert.equal(requests.length, 2);
});
