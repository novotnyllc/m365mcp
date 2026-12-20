import assert from "node:assert/strict";
import test from "node:test";
import { build } from "esbuild";
import { Miniflare, convertV4MiniflareOptions, Response } from "miniflare";

const fixture = `
import { DurableObject } from "cloudflare:workers";
import { programs } from "../src/loader.ts";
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
  runner = programs(this.ctx.storage.sql, this.env, this.reader);
  async fetch(request) {
    const grant = {
      identity: { tid: "synthetic", oid: "test" }, clientId: "fixture", lineage: "one",
      generation: 1, revision: 1, rev: "rev", policyVersion: "v1", rights: [...rights, programRight],
      recheck() {},
      async dispatch(id, prepare) {
        if (renewal) await new Promise(r => setTimeout(r, 100));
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
      return Response.json({ error: e.code ?? "unknown" });
    }
  }
}
export default { fetch(request, env) { return env.DO.getByName("test").fetch(request); } };`;

async function setup(t, limit = "100") {
  const { outputFiles } = await build({
    stdin: { contents: fixture, resolveDir: import.meta.dirname },
    write: false, bundle: true, format: "esm", external: ["node:*", "cloudflare:*"],
  });
  const requests = [];
  const runtime = new Miniflare(convertV4MiniflareOptions({
    cf: false, host: "127.0.0.1", workers: [{
      name: "fixture", modules: true, script: outputFiles[0].text, compatibilityDate: "2026-12-17",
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
  const delayed = 'await new Promise(r=>setTimeout(r,100)); return {data:await read("mail.unread",{})}';
  for (const trigger of [{ disconnect: true }, { revoke: true }]) {
    assert.deepEqual(await send(delayed, trigger), { error: "unavailable" });
  }
  const started = Date.now();
  const pending = send(delayed.replace("100", "5300"));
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
    'void read("mail.unread", {}).catch(()=>{}); await new Promise(r=>setTimeout(r,20)); return {data:1}',
    'await Promise.all([1,2,3].map(()=>read("mail.unread",{})));return {data:1}',
  ]) {
    assert.deepEqual(await send(code, { renewal: true }), { error: "unavailable" });
  }
  await new Promise(resolve => setTimeout(resolve, 150));
  assert.equal(requests.length, 0);
  assert.equal((await send(count)).data, 2);
});
