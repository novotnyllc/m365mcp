import assert from "node:assert/strict";
import { createHash, randomBytes } from "node:crypto";
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import test from "node:test";
import { buildWorker } from "../../../guest.mjs";
import { convertV4MiniflareOptions, Miniflare, Response } from "miniflare";

const id = "program-probe-once";
const config = path => JSON.parse(readFileSync(new URL(path, import.meta.url), "utf8"));
const caller = config("./wrangler.example.jsonc");
const probe = config("../wrangler.example.jsonc");

async function bundle(path) {
  const { modules } = await buildWorker({ entryPoints: [fileURLToPath(new URL(path, import.meta.url))] });
  return modules;
}

async function setup(t, target) {
  const token = randomBytes(32).toString("hex");
  const name = caller.exports.ProbeCaller.name;
  let outbound = 0;
  const local = {
    compatibilityDate: caller.compatibility_date,
    outboundService() { outbound++; return new Response(null, { status: 403 }); },
  };
  const runtime = new Miniflare(convertV4MiniflareOptions({
    cf: false, host: "127.0.0.1", workers: [{
      ...local, name: "caller", modules: await bundle("./index.ts"), compatibilityFlags: caller.compatibility_flags,
      bindings: { SINGLE_USE: token }, serviceBindings: { TARGET: target ?? { name: "probe" } },
      // Test-only handle for starting the local Workflow. Deployment exports the class without a self-binding.
      workflows: { RUN: { name, className: "ProbeCaller" } },
      workflowExports: { ProbeCaller: { name } },
    }, ...(target ? [] : [{
      ...local, name: "probe", modules: await bundle("../index.ts"), compatibilityFlags: probe.compatibility_flags,
      bindings: {
        PROBE_ORIGIN: "https://fixture.invalid", PROBE_METADATA_ORIGIN: "https://metadata.invalid",
        PROBE_SHA256: createHash("sha256").update(token).digest("hex"),
      },
      outboundService(request) {
        assert.equal(request.method, "GET");
        assert.equal(request.url, "https://metadata.invalid/.well-known/oauth-protected-resource/mcp");
        return Response.json({ resource: "https://metadata.invalid/mcp" });
      },
      workerLoaders: { LOADER: {} }, durableObjects: { PROBE: { className: "ProgramProbe", useSQLite: true } },
    }])],
  }));
  t.after(async () => {
    await runtime.dispose();
    assert.equal(outbound, 0);
  });
  const { RUN } = await runtime.getBindings("caller");
  return async options => {
    const instance = await RUN.create(options);
    const view = await runtime.unsafeIntrospectWorkflowInstance("caller", "ProbeCaller", instance.id);
    try {
      await view.waitForStatus("complete");
      return JSON.parse(JSON.stringify(await view.getOutput()));
    } finally {
      await view.dispose();
    }
  };
}

test("the exported Workflow has only its private target and native secret", () => {
  assert.deepEqual(caller.services, [{ binding: "TARGET", service: "replace-with-private-probe" }]);
  assert.deepEqual(caller.secrets.required, ["SINGLE_USE"]);
  assert.deepEqual(caller.exports, { ProbeCaller: { type: "workflow", name: "replace-with-private-workflow" } });
  assert.deepEqual(caller.routes, []);
  assert.equal(caller.workers_dev || caller.preview_urls || caller.logpush || caller.observability.enabled, false);
  assert.equal(caller.triggers ?? caller.workflows ?? caller.vars, undefined);
});

test("native Workflow invokes the closed synthetic Worker and returns only the report", { timeout: 30000 }, async t => {
  const run = await setup(t);
  const result = await run({ id });
  assert.deepEqual(result, {
    status: 200, disabled: true, first: true, second: true, metadataReachable: true, egressDenied: true, cancellation: true, deadline: true,
    fuel: true, asyncFuel: true, fuelTimely: true, control: true, recovery: true, attempts: true, reads: true,
  });
});

test("the wrong instance ID and nonempty parameters make no request", { timeout: 10000 }, async t => {
  let calls = 0;
  const run = await setup(t, () => { calls++; return new Response(null, { status: 409 }); });
  assert.deepEqual(await run({ id: "wrong" }), { status: 0 });
  assert.deepEqual(await run({ id, params: { input: true } }), { status: 0 });
  assert.equal(calls, 0);
});

for (const [reason, response, status] of [
  ["unexpected fields", Response.json({ internal: "unexpected" }), 0],
  ["invalid JSON", new Response("private", { headers: { "Content-Type": "application/json" } }), 0],
  ["replay", new Response("private", { status: 409 }), 409],
]) {
  test("one attempt returns only a fixed status on " + reason, { timeout: 10000 }, async t => {
    const calls = [];
    const run = await setup(t, async request => {
      calls.push([request.method, request.url, await request.text()]);
      return response;
    });
    assert.deepEqual(await run({ id }), { status });
    assert.deepEqual(calls, [["POST", "https://fixture.invalid/probe", ""]]);
  });
}
