import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { resolve } from "node:path";
import test from "node:test";
import { convertV4MiniflareOptions, Miniflare } from "miniflare";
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
  async cleanup() {
    const storage = this.ctx.storage;
    const next = Date.now() + 60_000;
    storage.sql.exec("INSERT INTO broker_tokens (id,kind,expires) VALUES ('old','spent',0), ('live','spent',?)", next);
    await super.alarm();
    return storage.sql.exec("SELECT id FROM broker_tokens").one().id === 'live' && await storage.getAlarm() === next;
  }
}`;

test("workerd gates cold concurrent calls and alarms on one validated application per object", async t => {
  const { modules } = await buildWorker({ stdin: { contents: probe, resolveDir: app } });
  const issuer = "https://example.invalid";
  const runtime = new Miniflare(convertV4MiniflareOptions({
    cf: false, host: "127.0.0.1", modules,
    compatibilityDate: config.compatibility_date, compatibilityFlags: config.compatibility_flags,
    durableObjects: { BROKER: { className: "Probe", useSQLite: true } },
    bindings: {
      ISSUER: issuer, ENTRA_CLIENT_ID: crypto.randomUUID(),
      BROKER_KEYS: JSON.stringify({ active: "test", keys: { test: opaque() } }),
    },
    outboundService() { throw Error("Unexpected outbound request"); },
  }));
  t.after(() => runtime.dispose());
  const objects = await runtime.getDurableObjectNamespace("BROKER");
  const get = name => objects.getByName(name);
  const snapshotOf = async name => JSON.parse(await get(name).snapshot());
  const snapshots = await Promise.all(Array.from({ length: 8 }, () => snapshotOf("authority")));
  assert.equal(snapshots[0].reads, 1);
  for (const snapshot of snapshots) assert.deepEqual(snapshot, snapshots[0]);
  const metadata = await runtime.dispatchFetch(issuer + "/.well-known/oauth-authorization-server");
  assert.equal((await metadata.json()).issuer, issuer);
  assert.equal(await get("other").cleanup(), true);
  const other = await snapshotOf("other");
  assert.equal(other.reads, 1);
  assert.notEqual(other.version, snapshots[0].version);
  for (let i = 0; i < 2; i++) await assert.rejects(async () => get("invalid").snapshot(), /Invalid deployed policy/);
  assert.deepEqual(await snapshotOf("authority"), snapshots[0]);
});
