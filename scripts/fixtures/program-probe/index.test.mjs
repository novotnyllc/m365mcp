import assert from "node:assert/strict";
import { createHash, randomBytes } from "node:crypto";
import { readFileSync } from "node:fs";
import { resolve } from "node:path";
import test from "node:test";
import { build } from "esbuild";
import { convertV4MiniflareOptions, Miniflare, Response } from "miniflare";
import { cpu } from "./cpu.ts";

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

async function setup(t, loader) {
  const { outputFiles, metafile } = await build({
    entryPoints: [resolve(import.meta.dirname, config.main)], bundle: true, format: "esm",
    write: false, metafile: true, external: ["node:*", "cloudflare:*"],
  });
  assert.ok(!Object.keys(metafile.inputs).some(path => /\/(oauth|entra|transport|effects)\.ts$/.test(path)));
  const token = randomBytes(32).toString("hex");
  let outbound = 0;
  const runtime = new Miniflare(convertV4MiniflareOptions({
    cf: false, host: "127.0.0.1", workers: [{
      name: "fixture", modules: true, script: outputFiles[0].text,
      compatibilityDate: config.compatibility_date, compatibilityFlags: config.compatibility_flags,
      durableObjects: { PROBE: { className: "ProgramProbe", useSQLite: true } },
      ...(loader && { workerLoaders: { LOADER: {} } }),
      bindings: { PROBE_ORIGIN: origin, PROBE_SHA256: createHash("sha256").update(token).digest("hex") },
      outboundService() { outbound++; return new Response(null, { status: 403 }); },
    }],
  }));
  t.after(async () => {
    await runtime.dispose();
    assert.equal(outbound, 0);
  });
  return (options = {}, url = origin + "/probe") => runtime.dispatchFetch(url, {
    method: "POST", ...options, headers: { Authorization: "Bearer " + token, ...options.headers },
  });
}

test("only one authenticated empty POST can run the fixed native suite", async t => {
  const send = await setup(t, true);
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
    disabled: true, first: true, second: true, cancellation: true, deadline: true,
    cpuStopped: false, cpuEnforced: false, cpuCompleted: true, recovery: true, attempts: true, reads: true,
  });
  assert.equal((await send()).status, 409);
});

test("a missing loader consumes the one shot without a retry or diagnostics", async t => {
  const send = await setup(t, false);
  const response = await send();
  assert.equal(response.status, 503);
  assert.equal(await response.text(), "");
  assert.equal((await send()).status, 409);
});

test("only a CPU-specific runtime rejection counts as native CPU evidence", async () => {
  for (const [message, cpuEnforced] of [
    ["Worker exceeded CPU time limit.", true], ["Script startup exceeded CPU time limit", false],
    ["timeout", false], ["internal error", false],
  ]) {
    const loader = {
      load(code) {
        assert.equal(code.globalOutbound, null);
        assert.deepEqual(code.env, {});
        assert.deepEqual(code.limits, { cpuMs: 50, subRequests: 10 });
        return { getEntrypoint: () => ({ async fetch() { throw Error(message); } }) };
      },
    };
    assert.deepEqual(await cpu(loader), { cpuEnforced, cpuCompleted: false });
  }
});
