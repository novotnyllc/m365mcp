import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { resolve } from "node:path";
import test from "node:test";
import { convertV4MiniflareOptions, Miniflare, Response } from "miniflare";
import { opaque } from "@m365mcp/broker/src/clients.ts";
import { buildWorker } from "../../../scripts/guest.mjs";

const app = resolve(import.meta.dirname, "..");
const config = JSON.parse(readFileSync(resolve(app, "wrangler.jsonc"), "utf8"));

test("expanded startup has one local lazy boundary and no external dynamic import", async () => {
  const { modules, metafile } = await buildWorker({ entryPoints: [resolve(app, "src/release.ts")] });
  assert.deepEqual(modules.map(m => m.type), ["ESModule", "CompiledWasm"]);
  const [bundle] = Object.values(metafile.outputs);
  assert.deepEqual(bundle.exports.sort(), ["M365Broker", "default"]);
  assert.ok(bundle.imports.every(i => i.kind === "import-statement"));
  const imports = metafile.inputs[bundle.entryPoint].imports.filter(i => !i.external);
  assert.deepEqual(imports.map(i => i.kind), ["dynamic-import"]);
  assert.ok(imports[0].path.endsWith("/release-application.ts"));
});

// Only this test subclass has inspection RPCs. The inherited front handler,
// initialization gate, SQLite startup, metadata and alarm handlers are real.
const probe = `
import worker, { M365Broker } from "./src/release.ts";
export default worker;
export class Probe extends M365Broker {
  constructor(ctx, env) {
    let reads = 0;
    super(ctx, {
      ...env,
      ENTRA_OIDC: { getToken() { throw Error("Unexpected OIDC"); } },
      get BROKER_POLICY() {
        ++reads;
        if (ctx.id.name === "invalid") return "m365-v1.invalid";
        return JSON.stringify({ version: ctx.id.name, tenants: {} });
      },
    });
    this.reads = () => reads;
    this.instance = crypto.randomUUID();
  }
  snapshot() {
    const { version } = this.ctx.storage.sql.exec("SELECT version FROM broker_policy WHERE id=1").one();
    return JSON.stringify({ reads: this.reads(), instance: this.instance, version });
  }
  async armAndEvict() {
    await this.ctx.storage.setAlarm(Date.now() + 500);
    await this.ctx.storage.sync();
    this.ctx.abort("cold alarm test");
  }
  async alarm() {
    const snapshot = this.snapshot();
    if (await this.cleanup()) await this.env.OBSERVE.fetch("https://wake.invalid", { method: "POST", body: snapshot });
  }
  async cleanup() {
    const storage = this.ctx.storage;
    const next = Date.now() + 60_000;
    storage.sql.exec("INSERT INTO broker_tokens (id,kind,expires) VALUES ('old','spent',0), ('live','spent',?)", next);
    await super.alarm();
    return storage.sql.exec("SELECT id FROM broker_tokens").one().id === 'live' && await storage.getAlarm() === next;
  }
}`;

const issuer = "https://example.invalid";
function options(modules, wake) {
  return convertV4MiniflareOptions({
    cf: false, host: "127.0.0.1", modules,
    compatibilityDate: config.compatibility_date, compatibilityFlags: config.compatibility_flags,
    durableObjects: { BROKER: { className: "Probe", useSQLite: true } },
    bindings: {
      ISSUER: issuer, ENTRA_CLIENT_ID: crypto.randomUUID(),
      BROKER_KEYS: JSON.stringify({ active: "test", keys: { test: opaque() } }),
    },
    serviceBindings: wake && { OBSERVE: async request => {
      wake(await request.json());
      return new Response(null);
    } },
    outboundService() { throw Error("Unexpected outbound request"); },
  });
}

test("workerd gates cold concurrent calls and alarms on one validated application per object", { timeout: 15_000 }, async t => {
  const { modules } = await buildWorker({ stdin: { contents: probe, resolveDir: app } });
  const wake = Promise.withResolvers();
  const runtime = new Miniflare(options(modules, wake.resolve));
  t.after(() => runtime.dispose());
  const objects = await runtime.getDurableObjectNamespace("BROKER");
  const get = name => objects.getByName(name);
  const snapshotOf = async name => JSON.parse(await get(name).snapshot());
  const snapshots = await Promise.all(Array.from({ length: 8 }, () => snapshotOf("authority")));
  assert.equal(snapshots[0].reads, 1);
  for (const snapshot of snapshots) assert.deepEqual(snapshot, snapshots[0]);
  const metadata = await runtime.dispatchFetch(issuer + "/.well-known/oauth-authorization-server");
  assert.equal((await metadata.json()).issuer, issuer);
  // No intervening request can initialize this object after its explicit reset.
  const armed = await snapshotOf("other");
  await assert.rejects(async () => get("other").armAndEvict(), /cold alarm test/);
  const other = await wake.promise;
  assert.notEqual(other.instance, armed.instance);
  assert.equal(other.version, armed.version);
  assert.equal(other.reads, 1);
  assert.notEqual(other.version, snapshots[0].version);
  assert.deepEqual(await snapshotOf("authority"), snapshots[0]);
});

// Reopen the same local namespace with a test-only inspector after startup fails.
// No failing application can serve an inspection request itself.
const inspector = [{ type: "ESModule", path: "index.js", contents: `
import { DurableObject } from "cloudflare:workers";
export class Probe extends DurableObject {
  seed() {
    this.ctx.storage.sql.exec("CREATE TABLE m365_cursors(kept TEXT); INSERT INTO m365_cursors VALUES ('intact')");
  }
  tables() {
    return this.ctx.storage.sql.exec("SELECT name FROM sqlite_schema WHERE type='table' AND name NOT GLOB '_cf_*' ORDER BY name")
      .toArray().map(row => row.name).join(",");
  }
  sentinel() { return this.ctx.storage.sql.exec("SELECT kept FROM m365_cursors").one().kept; }
}
export default { fetch() { throw Error("Unexpected fetch"); } };
` }];

test("a failed bundled dependency stays failed across same-isolate constructions before any schema write", async t => {
  const { modules } = await buildWorker({ stdin: { contents: probe, resolveDir: app } });
  // Interrupt a real dependency before its result is assigned. Leave the emitted
  // module cache, factory binding, import and object constructor untouched.
  const dependency = "release = pinnedRelease(releasePins);";
  const source = modules[0].contents;
  assert.equal(source.split(dependency).length, 2);
  assert.match(source, /init_release_selection\(\);\s*createReleaseApplication = /);
  modules[0].contents = source.replace(dependency, `
    if (typeof createReleaseApplication !== "undefined") throw Error("Premature factory");
    throw Error("Failed dependency " + crypto.randomUUID());`);
  const runtime = new Miniflare(options(modules));
  t.after(() => runtime.dispose());
  const objects = await runtime.getDurableObjectNamespace("BROKER");
  let failure;
  for (const name of ["first", "second"]) {
    await assert.rejects(async () => objects.getByName(name).snapshot(), error => {
      assert.match(error.message, /Failed dependency [a-f0-9-]{36}/);
      failure ??= error.message;
      assert.equal(error.message, failure);
      return true;
    });
  }
  await runtime.setOptions(options(inspector));
  const inspectorObjects = await runtime.getDurableObjectNamespace("BROKER");
  for (const name of ["first", "second"]) assert.equal(await inspectorObjects.getByName(name).tables(), "");
});

test("malformed policy precedes SQL and incompatible SQLite setup cannot admit a request", async t => {
  const runtime = new Miniflare(options(inspector));
  t.after(() => runtime.dispose());
  const initial = await runtime.getDurableObjectNamespace("BROKER");
  await initial.getByName("schema").seed();
  const { modules } = await buildWorker({ stdin: { contents: probe, resolveDir: app } });
  await runtime.setOptions(options(modules));
  const objects = await runtime.getDurableObjectNamespace("BROKER");
  for (let i = 0; i < 2; i++) {
    await assert.rejects(async () => objects.getByName("invalid").snapshot(), /Invalid deployed policy/);
    await assert.rejects(async () => objects.getByName("schema").snapshot(), /no such column: lineage/);
  }
  await runtime.setOptions(options(inspector));
  const inspectorObjects = await runtime.getDurableObjectNamespace("BROKER");
  assert.equal(await inspectorObjects.getByName("invalid").tables(), "");
  assert.equal(await inspectorObjects.getByName("schema").sentinel(), "intact");
  assert.equal(await inspectorObjects.getByName("schema").tables(), "m365_cursors");
});
