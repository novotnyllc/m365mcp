import { referencePattern } from "@m365mcp/graph/src/references.ts";
import { PROGRAM_SEAL } from "../src/program-version.ts";
import assert from "node:assert/strict";
import test from "node:test";
import { buildWorker } from "../../../scripts/guest.mjs";
import { Miniflare, convertV4MiniflareOptions, Response } from "miniflare";

const fixture = `
import { DurableObject } from "cloudflare:workers";
import { guestModules } from "../src/guest-modules.ts";
import { programs, ProgramFuelExhausted } from "../src/loader.ts";
import { programRight } from "../src/program-policy.ts";
import { rights } from "@m365mcp/graph/src/catalog.ts";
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
  runner = programs(this.ctx.storage, this.env, this.reader, guestModules);
  async fetch(request) {
    const {input, direct, disconnect, revoke, renewal, lineage = "one"} = await request.json();
    const grant = {
      identity: { tid: "synthetic", oid: "test" }, clientId: "fixture", lineage,
      generation: 1, revision: 1, rev: "rev", policyVersion: "v1", rights: [...rights, programRight],
      recheck() {},
      async dispatch(id, prepare) {
        if (renewal) await new Promise(r => setTimeout(r, renewal));
        if (id !== "mail.read") throw Error();
        return prepare("fixture")();
      },
    };
    if (direct?.receipt) return Response.json((await this.reader.mailResult(grant, "mail.move", "HiddenMessage",
      { parent: "HiddenChild", thread: "HiddenConversation" })).id);
    if (direct) return Response.json(await this.reader.read(grant, direct.op ?? "mail.unread", direct.args ?? {}, direct.cursor));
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

async function setup(t, limit = "100", { page, modulesSource } = {}) {
  const contents = modulesSource ? fixture.replace("this.reader, guestModules", "this.reader, " + modulesSource) : fixture;
  const { modules } = await buildWorker({ stdin: { contents, resolveDir: import.meta.dirname } });
  const requests = [];
  const runtime = new Miniflare(convertV4MiniflareOptions({
    cf: false, host: "127.0.0.1", workers: [{
      name: "fixture", modules, compatibilityDate: "2026-12-17",
      compatibilityFlags: ["nodejs_compat", "fetch_redirect_error", "rpc_dispose_cancels_call", "enable_abortsignal_rpc", "request_signal_passthrough"],
      workerLoaders: { LOADER: {} }, durableObjects: { DO: { className: "Authority", useSQLite: true } },
      bindings: { PROGRAMS_VERIFIED: PROGRAM_SEAL, PROGRAMS_MONTHLY_LIMIT: limit, CANARY: "private" },
      outboundService(request) {
        requests.push(request);
        const url = new URL(request.url);
        if (url.origin !== "https://graph.microsoft.com") return new Response("unexpected", { status: 403 });
        if (page) return page(url);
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
  assert.deepEqual(week.map(item => item.receivedDateTime), ["2026-12-18T00:00:00Z", "2026-12-14T00:00:00Z"]);
  for (const item of week) {
    assert.match(item.id, referencePattern);
    assert.match(item.conversationId, referencePattern);
  }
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

test("trusted Worker canaries are fresh, null egress fails locally and failed compilation burns the isolate", async t => {
  // The fixed local wrapper uses the application's loader, options and actual guest entrypoint.
  // The parent Miniflare outboundService is also closed and counts any attempted fallback.
  const wrapper = `
    import Guest from "./trusted.js";
    export default class extends Guest {
      async run() {
        const fresh = !globalThis.nativeMarker;
        globalThis.nativeMarker = true;
        let blocked = false;
        try { await fetch("https://fixture.invalid/never"); }
        catch (error) { blocked = error.message.includes("not permitted to access the internet"); }
        let disposed = 0;
        const stub = () => Object.assign(async () => { throw Error(); }, {
          [Symbol.dispose]() { disposed++; }
        });
        const failed = await super.run(stub(), "return {");
        const retry = await super.run(stub(), "return {data:1}");
        return JSON.stringify({data:[fresh,blocked,failed === "",retry === "",disposed === 2]});
      }
    }`;
  const modulesSource = `() => {
    const trusted = guestModules();
    return {...trusted, "trusted.js": trusted["main.js"], "main.js": ${JSON.stringify(wrapper)}};
  }`;
  const { send, requests } = await setup(t, "2", { modulesSource });
  for (let i = 0; i < 2; i++) {
    assert.deepEqual((await send("return {data:1}")).data, [true, true, true, true, true]);
  }
  assert.equal(requests.length, 0);
});

test("four realistic unread pages fit one budget and match independently filtered messages", async t => {
  const messages = Array.from({ length: 40 }, (_, i) => ({
    id: "A".repeat(151) + i, conversationId: "B".repeat(44) + (i % 5),
    subject: "Review the weekly project plan, release schedule and outstanding items – " + i,
    from: { emailAddress: { address: "person" + (i % 3) + "@fixture.invalid" } },
    receivedDateTime: "2026-12-" + (10 + i % 14) + "T19:04:21Z", isRead: false,
  }));
  assert.ok(JSON.stringify(messages).length > 16000);
  const { send, requests } = await setup(t, "1", { page(url) {
    const start = Number(url.searchParams.get("$skip"));
    const value = messages.slice(start, start + 10);
    url.searchParams.set("$skip", String(start + 10));
    return Response.json(start === 30 ? { value } : { value, "@odata.nextLink": url.href });
  } });
  const expected = messages.filter(message => {
    const date = Date.parse(message.receivedDateTime);
    return date >= Date.UTC(2026, 11, 14) && date < Date.UTC(2026, 11, 21);
  }).map(message => message.subject);
  const result = await send(`const selected = []; let cursor;
    do {
      const page = await read("mail.unread", {limit:10}, cursor);
      for (const item of page.items) {
        if (item.receivedDateTime >= "2026-12-14" && item.receivedDateTime < "2026-12-21") selected.push(item.subject);
      }
      cursor = page.cursor;
    } while(cursor);
    return {data:selected}`);
  assert.deepEqual(result, { data: expected, coverage: { calls: 4, complete: true } });
  assert.equal(requests.length, 4);
});

test("all eight mail reads share protected handles across direct and guest calls only on the issuing grant", async t => {
  const folder = { id: "HiddenRoot", displayName: "Inbox", unreadItemCount: 2, childFolderCount: 1 };
  const child = { ...folder, id: "HiddenChild", displayName: "Work", parentFolderId: folder.id };
  const message = { id: "HiddenMessage", conversationId: "HiddenConversation", from: null, subject: "Report",
    isRead: false, receivedDateTime: "2026-12-18T00:00:00Z", parentFolderId: child.id };
  let changed = {};
  const { send, requests } = await setup(t, "50", { page(url) {
    const fields = url.searchParams.get("$select").split(",");
    switch (url.pathname) {
      case "/v1.0/me/mailFolders": return Response.json({ value: [folder] });
      case "/v1.0/me/mailFolders/HiddenRoot/childFolders":
        assert.ok(fields.includes("parentFolderId"));
        return Response.json({ value: [child] });
      case "/v1.0/me/mailFolders/HiddenChild/messages":
        assert.ok(fields.includes("parentFolderId"));
        return Response.json({ value: [message] });
      case "/v1.0/me/messages/HiddenMessage":
        return Response.json({ ...message, ...changed, body: { contentType: "text", content: "Read only" } });
      case "/v1.0/me/messages":
        return Response.json({ value: [message] });
      default: return new Response(null, { status: 403 });
    }
  } });
  const direct = (op, args) => send("", { direct: { op, args } });
  const guest = (op, args = {}, lineage) => send("", { lineage, input: {
    rev: "rev", reads: [op], code: "return {data:await read(" + JSON.stringify(op) + "," + JSON.stringify(args) + ")}",
  } });
  const item = page => {
    assert.doesNotMatch(JSON.stringify(page), /Hidden|parentFolderId/);
    assert.equal(page.complete, true);
    const [row] = page.items;
    assert.match(row.id, referencePattern);
    if (row.subject) assert.match(row.conversationId, referencePattern);
    return row;
  };
  const root = item(await direct("mail.folders"));
  const nested = item((await guest("mail.children", { id: root.id })).data);
  const summary = item(await direct("mail.folderMessages", { id: nested.id }));
  const detail = item((await guest("mail.get", { id: summary.id })).data);
  assert.equal(detail.body, "Read only");
  const thread = item(await direct("mail.thread", { id: detail.conversationId }));
  assert.equal(thread.subject, "Report");
  const otherRoot = item((await guest("mail.folders")).data);
  const otherChild = item(await direct("mail.children", { id: otherRoot.id }));
  const entry = item((await guest("mail.folderMessages", { id: otherChild.id })).data);
  assert.equal(item(await direct("mail.get", { id: entry.id })).body, "Read only");
  for (const [op, args] of [["mail.list", {}], ["mail.unread", {}], ["mail.search", { query: "Report" }]]) {
    const result = await guest(op, args);
    const entry = item(result.data);
    assert.deepEqual(result.coverage, { calls: 1, complete: true });
    assert.equal(item(await direct("mail.get", { id: entry.id })).body, "Read only");
    assert.equal(item((await guest("mail.thread", { id: entry.conversationId })).data).subject, "Report");
  }
  // An existing change grant can issue a receipt handle. The program only
  // receives read authority and must acquire a new handle through a read.
  const receipt = await send("", { direct: { receipt: true } });
  assert.match(receipt, referencePattern);
  assert.equal(item(await direct("mail.get", { id: receipt })).body, "Read only");
  const before = requests.length;
  for (const [op, id] of [["mail.get", receipt], ["mail.get", message.id], ["mail.thread", message.conversationId], ["mail.children", folder.id],
    ["mail.folderMessages", child.id], ["mail.get", root.id], ["mail.thread", summary.id], ["mail.get", summary.conversationId]]) {
    assert.ok((await guest(op, { id })).error);
  }
  assert.ok((await guest("mail.get", { id: summary.id }, "other")).error);
  assert.equal(requests.length, before);
  for (changed of [{ parentFolderId: "Other" }, { conversationId: "Other" }]) {
    assert.deepEqual(await guest("mail.get", { id: summary.id }), { error: "unavailable" });
  }
  assert.equal(requests.length, before + 2);
});
