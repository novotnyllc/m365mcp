import assert from "node:assert/strict";
import test from "node:test";
import { Miniflare, convertV4MiniflareOptions, Response } from "miniflare";
import { buildWorker } from "../../../scripts/guest.mjs";
import { PROGRAM_SEAL } from "../src/program-version.ts";
import { programs } from "../src/loader.ts";

const contents = `
import { DurableObject } from "cloudflare:workers";
import { guestModules } from "../src/guest-modules.ts";
import { programs, ProgramFuelExhausted } from "../src/loader.ts";
import { mcp } from "../src/mcp.ts";
export class Authority extends DurableObject {
  runner = programs(this.ctx.storage, this.env, guestModules);
  async fetch(request) {
    const { code, delay, revoke, disconnect, rpc } = await request.json();
    let valid = true;
    if (revoke) setTimeout(() => valid = false, 30);
    const grant = {
      scopes: ["Mail.Read"], abilities: ["mail.read"], recheck() { if (!valid) throw Error(); },
      async dispatch(prepare) {
        if (delay) await new Promise(r => setTimeout(r, delay));
        this.recheck();
        return prepare("isolated-bearer")();
      },
    };
    if (rpc) return mcp(new Request(request.url, { method: "POST",
      headers: { "mcp-protocol-version":"2025-06-18", "content-type":"application/json", accept:"application/json, text/event-stream" },
      body: JSON.stringify({ jsonrpc:"2.0", id:1, method:"tools/call", params:{ name:"microsoft365_execute", arguments:{ code } } })
    }), grant, this.runner);
    try {
      const result = await this.runner.run(grant, {code}, disconnect ? AbortSignal.timeout(30) : request.signal);
      return Response.json(result);
    } catch (e) {
      return Response.json({ error: e instanceof ProgramFuelExhausted ? "fuel" : "unavailable" });
    }
  }
}
export default { fetch(request, env) { return env.DO.getByName("test").fetch(request); } };`;

async function setup(t, limit = "100", source = contents) {
  const { modules } = await buildWorker({ stdin: { contents: source, resolveDir: import.meta.dirname } });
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
        if (url.pathname.endsWith("/large")) return Response.json({ data: "x".repeat(131073) });
        return Response.json({ value: [{ subject: "example" }] });
      },
    }],
  }));
  t.after(() => runtime.dispose());
  async function send(code, options = {}) {
    const response = await runtime.dispatchFetch("https://fixture.invalid/", {
      method: "POST", body: JSON.stringify({ code, ...options }),
    });
    assert.equal(response.status, 200);
    return response.json();
  }
  return { requests, send };
}

const query = 'await read({path:"/v1.0/me/messages",query:{"$top":1}})';
const sample = 'return {data:(' + query + ').body.value.length}';
const denied = {error:"unavailable"};

test("no guest without a qualified build, loader, matching seal and explicit monthly limit", () => {
  const storage = {sql: {exec() { throw Error("unexpected reservation"); }}};
  const config = { LOADER: {load() {}}, PROGRAMS_VERIFIED: PROGRAM_SEAL, PROGRAMS_MONTHLY_LIMIT: "1" };
  for (const env of [{}, {...config, LOADER:undefined}, {...config, PROGRAMS_VERIFIED:"old"},
    {...config, PROGRAMS_MONTHLY_LIMIT:"0"}, {...config, PROGRAMS_MONTHLY_LIMIT:"1001"}]) {
    assert.equal(programs(storage, env, () => ({})).enabled, false);
  }
});

test("workerd guest has no credentials, host bindings or direct network and reads through the same Graph GET", async t => {
  const { send, requests } = await setup(t);
  const script = `const last = typeof globalThis.canary;
    globalThis.canary = true;
    return {data:[last, typeof fetch, typeof caches, typeof env, typeof process, typeof console,
      typeof navigator, typeof Function, typeof WebAssembly, typeof eval]};`;
  for (let i = 0; i < 2; i++) assert.deepEqual((await send(script)).data, Array(10).fill("undefined"));
  assert.equal(requests.length, 0);
  const result = await send(sample, {rpc:true});
  assert.deepEqual(result.result, { content: [{type:"text", text:'{"data":1}'}], isError:false });
  const failed = await send("throw 1", {rpc:true});
  assert.deepEqual(failed.result, { content: [{type:"text", text:'{"error":"program_failed"}'}], isError:true });
  assert.equal(requests.length, 1);
  assert.equal(requests[0].method, "GET");
  assert.equal(requests[0].headers.get("authorization"), "Bearer isolated-bearer");
  assert.equal(new URL(requests[0].url).searchParams.get("$top"), "1");
  assert.deepEqual(await send(`return {data:(await Promise.all([read({path:"/v1.0/me"}),read({path:"/beta/me"})])).length}`), {data:2});
  assert.equal(requests.length, 3);
});

test("guest refuses writes, code generation, host overrides, large results and incomplete work", async t => {
  const { send, requests } = await setup(t);
  for (const code of [
    'return {data:await read({method:"POST",path:"/v1.0/me/sendMail",body:{}})}',
    'return {data:await read({path:"/v1.0/$batch"})}',
    'return {data:await read({path:"/v1.0/me",headers:{Authorization:"x"}})}',
    'return {data:await read({path:"https://example.invalid/v1.0/me"})}',
    'return {data:await read({path:"/v1.0/me",headers:{Prefer:"redeemSharingLink"}})}',
    'return {data:await read({path:"/v1.0/me",query:{k:"a".repeat(4096)}})}',
    'return {data:1,proposal:{}}', 'return {data:eval("1")}', 'return {data:read.constructor("1")()}',
    'return {data:(async()=>{}).constructor("1")()}', 'await new Promise(()=>{});return {data:1}',
    'return {data:await import("node:process")}', '// export\nreturn {data:1}',
  ]) assert.deepEqual(await send(code), denied, code);
  assert.equal(requests.length, 0);
  assert.deepEqual(await send('return {data:await read({path:"/beta/me/messages/large"})}'), denied);
  assert.equal(requests.length, 1);
});

test("workerd metering, cancellation, revocation and the monthly reservation fail closed", async t => {
  const { send, requests } = await setup(t, "4");
  assert.deepEqual(await send("for (;;) {}"), {error:"fuel"});
  assert.deepEqual(await send(sample, {delay:150, disconnect:true}), denied);
  assert.deepEqual(await send(sample, {delay:150, revoke:true}), denied);
  assert.equal(requests.length, 0);
  assert.deepEqual(await send(sample), {data:1});
  assert.deepEqual(await send(sample), denied);
  assert.equal(requests.length, 1);
});
