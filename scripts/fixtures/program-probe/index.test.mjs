import assert from "node:assert/strict";
import { createHash, randomBytes } from "node:crypto";
import { readFileSync } from "node:fs";
import { resolve } from "node:path";
import test from "node:test";
import { buildWorker } from "../../guest.mjs";
import { convertV4MiniflareOptions, Miniflare, Response } from "miniflare";
import { emptyBody, metadataURL, nativeCanary, reachable } from "./controls.ts";
import { simulatedReads } from "./reads.ts";

const config = JSON.parse(readFileSync(new URL("./wrangler.example.jsonc", import.meta.url), "utf8"));
const origin = "https://fixture.invalid";

test("the closed configuration has no ingress, credentials, logs or production targets", () => {
  assert.equal(config.name, undefined);
  assert.equal(config.vars, undefined);
  assert.equal(config.workers_dev, false);
  assert.equal(config.preview_urls, false);
  assert.equal(config.logpush, false);
  assert.equal(config.observability.enabled, false);
  assert.deepEqual(config.routes, []);
  assert.deepEqual(config.secrets.required, ["PROBE_SHA256"]);
  assert.deepEqual(config.worker_loaders, [{ binding: "LOADER" }]);
  assert.deepEqual(config.migrations[0].new_sqlite_classes, ["ProgramProbe"]);
  assert.deepEqual(config.durable_objects.bindings, [{ name: "PROBE", class_name: "ProgramProbe" }]);
});

async function setup(t, loader, metadata = "https://metadata.invalid", status = 200) {
  const { modules, metafile } = await buildWorker({ entryPoints: [resolve(import.meta.dirname, config.main)] });
  assert.ok(!Object.keys(metafile.inputs).some(path => /\/(oauth|entra|transport|effects)\.ts$/.test(path)));
  const token = randomBytes(32).toString("hex");
  let outbound = 0;
  const runtime = new Miniflare(convertV4MiniflareOptions({
    cf: false, host: "127.0.0.1", workers: [{
      name: "fixture", modules,
      compatibilityDate: config.compatibility_date, compatibilityFlags: config.compatibility_flags,
      durableObjects: { PROBE: { className: "ProgramProbe", useSQLite: true } },
      ...(loader && { workerLoaders: { LOADER: {} } }),
      bindings: {
        PROBE_ORIGIN: origin, PROBE_METADATA_ORIGIN: metadata,
        PROBE_SHA256: createHash("sha256").update(token).digest("hex"),
      },
      async outboundService(request) {
        outbound++;
        assert.equal(request.url, "https://metadata.invalid/.well-known/oauth-protected-resource/mcp");
        assert.equal(request.method, "GET");
        assert.equal(request.headers.has("authorization") || request.headers.has("cookie"), false);
        assert.equal(await request.text(), "");
        return Response.json({ resource: "https://metadata.invalid/mcp" }, { status });
      },
    }],
  }));
  t.after(async () => {
    await runtime.dispose();
    assert.equal(outbound, loader && metadata === "https://metadata.invalid" ? 1 : 0);
  });
  const send = (options = {}, url = origin + "/probe") => runtime.dispatchFetch(url, {
    method: "POST", ...options, headers: { Authorization: "Bearer " + token, ...options.headers },
  });
  const namespace = await runtime.getDurableObjectNamespace("PROBE");
  return { send, direct: (name, key = token) => namespace.getByName(name).run(key) };
}

test("only one authenticated empty POST can run the fixed native suite", async t => {
  const { send } = await setup(t, true);
  for (const options of [{ method: "GET" }, { body: "{}" }, { headers: { Authorization: "" } },
    { headers: { Origin: origin } }, { headers: { "Content-Encoding": "gzip" } },
    { headers: { Authorization: "Bearer " + randomBytes(32).toString("hex") } }]) {
    assert.equal((await send(options)).status, 404);
  }
  for (const url of ["https://other.invalid/probe", origin + "/probe?input=x", origin + "/other"]) {
    assert.equal((await send({}, url)).status, 404);
  }
  const responses = await Promise.all([send(), send()]);
  assert.deepEqual(responses.map(response => response.status).sort(), [200, 409]);
  const response = responses.find(r => r.status === 200);
  assert.equal(response.headers.get("cache-control"), "no-store");
  const result = await response.json();
  assert.deepEqual(result, {
    disabled: true, first: true, second: true, metadataReachable: true, egressDenied: true, cancellation: true, deadline: true,
    fuel: true, asyncFuel: true, fuelTimely: true, control: true, recovery: true, attempts: true, reads: true,
  });
  assert.equal((await send()).status, 409);
});

test("malformed deployment settings fail before spending the one shot", async t => {
  const { send, direct } = await setup(t, false);
  assert.equal((await direct("other")).status, 404);
  assert.equal((await direct("authority", randomBytes(32).toString("hex"))).status, 404);
  const response = await send();
  assert.equal(response.status, 503);
  assert.equal(await response.text(), "");
  assert.equal((await send()).status, 503);
  const invalid = await setup(t, true, "https://metadata.invalid/unapproved");
  for (let i = 0; i < 2; i++) assert.equal((await invalid.send()).status, 503);
});

test("an unreachable positive control ends the admitted suite", async t => {
  const { send } = await setup(t, true, "https://metadata.invalid", 403);
  assert.equal((await send()).status, 503);
  assert.equal((await send()).status, 409);
});

test("the native wrapper cannot enter the interpreter on a response, timeout or unrelated denial", async t => {
  // Run the exact trusted wrapper against fixed local outcomes and a counting stand-in.
  for (const outcome of [
    "return new Response(null, {status:403})", 'throw Error("DNS error")',
    'throw new DOMException("Timed out", "TimeoutError")',
  ]) {
    const modules = [
      { type: "ESModule", path: "main.js", contents: `
        import Canary from "./canary.js";
        export default { async fetch() {
          const guest = new Canary();
          try { await guest.run(); } catch {}
          return Response.json(guest.entered);
        } };` },
      { type: "ESModule", path: "canary.js", contents: "const fetch = async () => { " + outcome + " };\n" + nativeCanary },
      { type: "Text", path: "target.txt", contents: "https://metadata.invalid/.well-known/oauth-protected-resource/mcp" },
      { type: "ESModule", path: "trusted.js", contents: "export default class { env = {}; entered = false; run() { this.entered = true; } }" },
    ];
    const runtime = new Miniflare(convertV4MiniflareOptions({
      cf: false, host: "127.0.0.1", workers: [{ name: "local", modules, compatibilityDate: config.compatibility_date,
        outboundService() { throw Error(); } }],
    }));
    t.after(() => runtime.dispose());
    const response = await runtime.dispatchFetch(origin);
    assert.equal(await response.json(), false);
  }
});

test("a delayed observer cannot make a late first guest read timely or hide missing signals", async t => {
  t.mock.timers.enable({ apis: ["Date", "setTimeout"], now: 100 });
  const mail = simulatedReads();
  const signal = new AbortController().signal;
  const start = Date.now();
  const observation = new Promise(resolve => setTimeout(() => resolve(mail.live(0, start)), 200));
  t.mock.timers.setTime(start + 201);
  await mail.read({}, "mail.unread", {}, undefined, signal);
  t.mock.timers.tick(50);
  assert.equal(await observation, false);
  await mail.direct();
  assert.equal(mail.calls.length, 1);
  await assert.rejects(mail.read({}, "mail.unread", {}));
  assert.equal(mail.calls.length, 2);
});

test("empty POST proof requires immediate EOF and refuses a stalled or misleading stream", async t => {
  t.mock.timers.enable({ apis: ["Date", "setTimeout"], now: 100 });
  assert.equal(await emptyBody(null), true);
  assert.equal(await emptyBody(new ReadableStream({ start(c) { c.close(); } })), true);
  for (const value of [new Uint8Array(), new Uint8Array([1])]) {
    const request = new Request(origin, {
      method: "POST", duplex: "half", headers: { "Content-Length": "0" },
      body: new ReadableStream({ start(c) { c.enqueue(value); c.close(); } }),
    });
    assert.equal(await emptyBody(request.body), false);
  }
  let canceled = false;
  const stalled = emptyBody(new ReadableStream({ cancel() { canceled = true; } }));
  t.mock.timers.tick(500);
  assert.equal(await stalled, false);
  assert.ok(canceled);
});

test("the positive control accepts only fixed anonymous metadata for the pinned origin", async t => {
  const pinned = "https://metadata.invalid";
  const target = pinned + "/.well-known/oauth-protected-resource/mcp";
  assert.equal(metadataURL(pinned), target);
  for (const value of [undefined, "http://metadata.invalid", pinned + "/", pinned + "?x", pinned + "#x",
    "https://user@metadata.invalid", "https://127.0.0.1", pinned + ":123", pinned + "\n"]) {
    assert.throws(() => metadataURL(value));
  }
  let reply;
  t.mock.method(globalThis, "fetch", async (url, options) => {
    assert.equal(url, target);
    assert.deepEqual(Object.keys(options).sort(), ["method", "redirect", "signal"]);
    assert.equal(options.method, "GET");
    assert.equal(options.redirect, "manual");
    return reply;
  });
  for (reply of [
    Response.redirect(pinned + "/mcp"),
    Response.json({ resource: pinned + "/other" }),
    Response.json({ resource: pinned + "/mcp", padding: "x".repeat(8192) }),
    new Response('{"resource":"other","resource":"https://metadata.invalid/mcp"}', {
      headers: { "Content-Type": "application/json" },
    }),
  ]) assert.equal(await reachable(target), false);
  reply = Response.json({ resource: pinned + "/mcp" });
  assert.equal(await reachable(target), true);
});
