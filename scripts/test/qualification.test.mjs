import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { readFileSync, mkdirSync, mkdtempSync, renameSync, rmSync, symlinkSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { test } from "node:test";
import { PROGRAM_SEAL, PROGRAM_WASM_SHA256 } from "../../apps/m365/src/program-version.ts";
import { meterQuickJS } from "../meter-quickjs.mjs";
import { reviewOptions } from "./qualification.mjs";
import { approvedPolicy, checkSettings, checkVersion, compare, privateDescriptor, qualifyShape, reviewed, wasmName } from "./qualification-artifacts.mjs";

const wasm = await meterQuickJS(readFileSync(new URL(import.meta.resolve("@jitl/quickjs-wasmfile-release-sync/wasm"))));

function fixture(t) {
  const root = mkdtempSync(join(tmpdir(), "qualification-"));
  t.after(() => rmSync(root, { recursive: true, force: true }));
  const upload = join(root, "upload");
  const scratch = join(root, "private");
  const put = (path, value) => {
    mkdirSync(dirname(path), { recursive: true });
    writeFileSync(path, typeof value === "string" ? value : JSON.stringify(value));
  };
  const worker = name => join(upload, name, ".cloudflare/output/v1/workers/default");
  const module = (name, code) => {
    put(join(worker(name), "bundle/index.js"), code);
    put(join(scratch, name, "index.js"), code);
  };
  for (const [name, config] of Object.entries(reviewed)) {
    put(join(worker(name), "../../config.json"), { buildContext: { isPreview: false, mode: "production" } });
    put(join(worker(name), "worker.config.json"), config);
    put(join(scratch, name, "README.md"), "private");
    put(join(scratch, name, "index.js.map"), "{}");
    if (name === "m365") {
      mkdirSync(join(worker(name), "bundle"));
      writeFileSync(join(worker(name), "bundle", wasmName), wasm, { flag: "wx" });
      writeFileSync(join(scratch, name, wasmName), wasm);
    }
    const guest = name === "m365" ? 'import guest from "./' + wasmName + '";\n' : "";
    module(name, guest + Object.keys(config.exports).map(key => "export class " + key + " {}").join("") +
      "export default {};\n//# sourceMappingURL=index.js.map\n");
  }
  return { root, upload, scratch, put, worker, module, run: () => qualifyShape(upload, scratch) };
}

test("closed prebuilt tree matches private modules, with private maps allowed", t => {
  const { run } = fixture(t);
  const result = run();
  assert.equal(result.shapeOnly, true);
  assert.equal(result.commit, undefined);
  assert.equal(result.artifacts.m365.wasm, PROGRAM_WASM_SHA256);
  assert.deepEqual(Object.keys(result.artifacts).sort(), ["backend", "m365", "scope-ferry"]);
  assert.match(result.artifacts.m365.module, /^[0-9a-f]{64}$/);
});

test("only M365 imports the pinned metered guest from an identical private build", t => {
  const { worker, scratch, module, run } = fixture(t);
  const privateWasm = join(scratch, "m365", wasmName);
  const uploaded = join(worker("m365"), "bundle", wasmName);
  writeFileSync(privateWasm, "drift");
  assert.throws(run, /Private WASM mismatch/);
  writeFileSync(uploaded, "drift");
  assert.throws(run, /Unexpected metered WASM/);
  for (const path of [privateWasm, uploaded]) writeFileSync(path, wasm);
  const source = "export class M365Broker {} export default {};";
  module("m365", source);
  assert.throws(run, /Expected one metered WASM import/);
  module("m365", 'import guest from "./' + wasmName + '";\n' + source);
  module("backend", 'import guest from "./' + wasmName + '";\nexport default {};');
  assert.throws(run, /Unexpected module import/);
});

test("only M365 can statically import node:zlib for Office archives", t => {
  const { run, module, scratch, worker, put } = fixture(t);
  const zlib = 'import { crc32, inflateRawSync } from "node:zlib";\n';
  for (const name of ["scope-ferry", "backend", "m365"]) {
    const source = readFileSync(join(scratch, name, "index.js"), "utf8");
    module(name, zlib + source);
    if (name === "m365") {
      run();
      put(join(worker(name), "bundle/index.js"), source);
      assert.throws(run, /bundle mismatch/);
    } else {
      assert.throws(run, /Unexpected module import/);
    }
    for (const invalid of ['import("node:zlib");', 'import "node:fs";', 'require("node:zlib");']) {
      module(name, invalid + "\n" + source);
      assert.throws(run, /Unexpected module import/);
    }
    for (const [call, id] of [["import", "unsupported-dynamic-import"], ["require", "unsupported-require-call"]]) {
      module(name, call + "(globalThis.moduleName);\n" + source);
      assert.throws(run, error => error.errors?.[0]?.id === id);
    }
    module(name, source);
  }
});

test("rejects configuration drift even if both bundles match", t => {
  const { worker, put, run } = fixture(t);
  for (const change of [
    c => { c.previewUrls = true; },
    c => { c.compatibilityDate = "2025-01-01"; },
    c => c.compatibilityFlags.pop(),
    c => { c.env.ENTRA_OIDC.audience = "wrong"; },
    c => { c.env.BACKEND.props.gateway = "other"; },
    c => { c.env.UNREVIEWED = { type: "text", value: "extra" }; },
    c => { c.env = []; },
    c => { c.manifest.modules["extra.js"] = { type: "esm" }; },
    c => { c.exports = {}; },
  ]) {
    const config = structuredClone(reviewed["scope-ferry"]);
    change(config);
    put(join(worker("scope-ferry"), "worker.config.json"), config);
    assert.throws(run, /configuration drift/);
  }
});

test("a Graph operation can end in ResourcesContent without embedding a source map", t => {
  const { module, run } = fixture(t);
  module("backend", 'export default { operation: "me.onenote.GetResourcesContent" };');
  run();
  for (const token of ["sourcesContent", "SOURCESCONTENT", '"sourcesContent": [']) {
    module("backend", "export default {}; /* " + token + " */");
    assert.throws(run, /Embedded map/);
  }
});

test("rejects inline maps, missing exports, extra modules and byte drift", t => {
  const { worker, put, module, run } = fixture(t);
  for (const source of [
    "export default {};\n//# sourceMappingURL=data:application/json;base64,e30=",
    'export default {}; /* {"sourcesContent":["private"]} */',
    'import "./extra.js"; export default {};',
    "export const wrong = 1;",
    "",
  ]) {
    module("backend", source);
    assert.throws(run);
  }
  put(join(worker("backend"), "bundle/index.js"), "export default {};");
  assert.throws(run, /bundle mismatch/);
});

test("rejects missing or extra artifacts and symlinks at every depth", t => {
  const { root, upload, scratch, worker, run } = fixture(t);
  for (const path of [upload, scratch, worker("backend"), join(worker("m365"), "bundle/index.js"), join(scratch, "backend/index.js")]) {
    const moved = join(root, "moved");
    renameSync(path, moved);
    assert.throws(run);
    symlinkSync(moved, path);
    assert.throws(run);
    rmSync(path);
    renameSync(moved, path);
  }
  const map = join(worker("backend"), "bundle/index.js.map");
  writeFileSync(map, "{}");
  assert.throws(run);
  rmSync(map);
  mkdirSync(join(worker("backend"), "extra"));
  assert.throws(run);
  rmSync(upload, { recursive: true });
  mkdirSync(upload);
  assert.throws(run);
});

function privateConfig(name, expanded = false) {
  const dir = name === "backend" ? "scripts/fixtures/backend" : "apps/" + name;
  const input = JSON.parse(readFileSync(join(dir, "wrangler.jsonc"), "utf8"));
  input.name += "-demo";
  input.main = expanded ? "../src/release.ts" : "../" + input.main;
  input.logpush = false;
  delete input.vars;
  if (input.services) input.services[0].service = "private-fixture";
  return input;
}

test("private descriptors keep the signed template, fixed entry and one approved broker domain", () => {
  for (const name of Object.keys(reviewed)) {
    const input = privateConfig(name);
    const descriptor = privateDescriptor(name, false, input);
    assert.deepEqual(descriptor.domains, []);
    assert.equal(descriptor.logpush, false);
    assert.deepEqual(descriptor.observability, { enabled: false });
    assert.equal(descriptor.name, input.name);
    assert.equal(descriptor.manifest.mainModule, "index.js");
    if (name === "scope-ferry") {
      assert.equal(descriptor.env.BACKEND.worker, "private-fixture");
      assert.deepEqual(Object.keys(descriptor.env).sort(), ["BACKEND", "BACKEND_OIDC", "BROKER", "ENTRA_OIDC"]);
    }
    input.routes = [{ pattern: "broker.example.org", custom_domain: true }];
    if (name === "backend") assert.throws(() => privateDescriptor(name, false, input));
    else assert.deepEqual(privateDescriptor(name, false, input).domains,
      [{ hostname: "broker.example.org", production: true, previews: false }]);
  }
  const expanded = privateConfig("m365", true);
  assert.equal(privateDescriptor("m365", true, expanded).manifest.mainModule, "release.js");
  assert.throws(() => privateDescriptor("m365", false, expanded));
  assert.throws(() => privateDescriptor("m365", true, privateConfig("m365")));
});

test("rejects alternate ingress, vars, overrides, extra rights and private configuration drift", () => {
  const route = { pattern: "broker.example.org", custom_domain: true };
  for (const change of [
    c => { c.vars = { ISSUER: "https://scope-ferry.example.invalid" }; },
    c => { c.env = { production: {} }; },
    c => { c.routes = [route, route]; },
    c => { c.routes = [{ ...route, pattern: "https://broker.example.org/" }]; },
    c => { c.routes = [{ ...route, custom_domain: false }]; },
    c => { c.workers_dev = true; },
    c => { c.preview_urls = true; },
    c => { c.logpush = true; },
    c => { c.observability.enabled = true; },
    c => { c.observability.logs = { enabled: true }; },
    c => { c.worker_loaders = [{ binding: "LOADER" }]; },
    c => { c.main = "../src/release.ts"; },
    c => { c.name = "invalid/name"; },
    c => { c.services[0].service = c.name; },
    c => { c.services[0].props.gateway = "other"; },
    c => { c.services[0].environment = "production"; },
    c => { c.oidc_tokens[0].alg = "other"; },
    c => { c.migrations = []; },
  ]) {
    const input = privateConfig("scope-ferry");
    change(input);
    assert.throws(() => privateDescriptor("scope-ferry", false, input));
  }
});

test("a matching pair of plausible bundles must match the independent rebuild", t => {
  const { root, upload, scratch, module, run } = fixture(t);
  const rebuilt = join(root, "rebuilt");
  const output = join(root, "prepared");
  mkdirSync(output);
  writeFileSync(join(output, "qualification.json"), "{}");
  mkdirSync(rebuilt);
  const original = readFileSync(join(scratch, "backend/index.js"));
  writeFileSync(join(rebuilt, "index.js"), original);
  module("backend", "export default { async fetch() { return new Response('changed'); } };");
  assert(run().shapeOnly);
  renameSync(join(upload, "backend"), join(output, "upload"));
  renameSync(join(scratch, "backend"), join(output, "private"));
  assert.throws(() => compare(output, rebuilt, reviewed.backend), /Signed module mismatch/);
  for (const path of ["private/index.js", "upload/.cloudflare/output/v1/workers/default/bundle/index.js"]) {
    writeFileSync(join(output, path), original);
  }
  assert.match(compare(output, rebuilt, reviewed.backend).module, /^[a-f0-9]{64}$/);
});

test("version readback pins the exact edition, id, mime, names and canonical bytes", t => {
  const { scratch } = fixture(t);
  const dir = join(scratch, "m365");
  const version = {
    ...settings("m365"),
    id: "00000000-1111-4222-8333-444444444444", main_module: "index.js", urls: [],
    modules: [wasmName, "index.js"].map(name => ({
      name, content_type: name === wasmName ? "application/wasm" : "application/javascript+module",
      content_base64: readFileSync(join(dir, name)).toString("base64"),
    })),
  };
  const check = data => checkVersion(Buffer.from(data), version.id, dir, reviewed.m365, "pinned", namespacePin);
  check(JSON.stringify(version));
  assert.throws(() => check('{"id":"duplicate",' + JSON.stringify(version).slice(1)));
  for (const change of [
    v => { v.id += "0"; },
    v => { v.usage_model = "unexpected"; },
    v => { v.placement = { mode: "smart" }; },
    v => { v.tail_consumers = [{ service: "other" }]; },
    v => { v.settings = {}; },
    v => { v.resources = { script: { placement: {} } }; },
    v => { v.modules[0].unexpected = true; },
    v => { v.bindings = []; },
    v => { v.main_module = "release.js"; },
    v => { v.urls = ["https://unexpected.example.org"]; },
    v => v.modules.shift(),
    v => v.modules.push(v.modules[1]),
    v => { v.modules[0].name = "other.wasm"; },
    v => { v.modules[1].content_type = "text/javascript"; },
    v => { v.modules[0].content_base64 += "\n"; },
    v => { v.modules[1].content_base64 = Buffer.from("export default {};").toString("base64"); },
  ]) {
    const input = structuredClone(version);
    change(input);
    assert.throws(() => check(JSON.stringify(input)));
  }
});

const namespaceID = "12345678".repeat(4);
const namespacePin = createHash("sha256").update(namespaceID).digest("hex");

function settings(name, pinned = true) {
  const broker = name !== "backend";
  const gateway = name === "scope-ferry";
  const secrets = broker ? ["ISSUER", "BROKER_KEYS", "ENTRA_CLIENT_ID", "BROKER_POLICY"] :
    ["INVITED_OID", "BROKER_APP_ID", "TENANT_ID", "BACKEND_APP_ID"];
  if (gateway) secrets.push("BACKEND_APP_ID");
  if (pinned) secrets.push(...broker ? ["ENTRA_OIDC_ISSUER", "ENTRA_OIDC_SUBJECT"] : ["BACKEND_OIDC_ISSUER", "BACKEND_OIDC_SUBJECT"]);
  const bindings = secrets.map(key => ({ name: key, type: "secret_text" }));
  const cls = gateway ? "ScopeFerryAuthority" : "M365Broker";
  if (broker) bindings.push(
    { name: "BROKER", type: "durable_object_namespace", class_name: cls, namespace_id: namespaceID },
    { name: "ENTRA_OIDC", type: "oidc_token", audience: "api://AzureADTokenExchange", alg: "RS256" },
  );
  if (gateway) bindings.push(
    { name: "BACKEND", type: "service", service: "private-fixture", environment: "production", props: { gateway: "scope-ferry" } },
    { name: "BACKEND_OIDC", type: "oidc_token", audience: "urn:scope-ferry:fixture", alg: "RS256" },
  );
  return {
    compatibility_date: "2026-12-17", compatibility_flags: reviewed[name].compatibilityFlags.toReversed(),
    exports: broker ? { [cls]: { type: "durable-object", storage: "sqlite" } } : {}, bindings,
  };
}

test("bootstrap and pinned installations require distinct exact secret sets for every Worker", () => {
  for (const name of Object.keys(reviewed)) {
    const config = privateDescriptor(name, false, privateConfig(name));
    const pin = name === "backend" ? "-" : namespacePin;
    for (const pinned of [false, true]) {
      const version = settings(name, pinned);
      const phase = pinned ? "pinned" : "bootstrap";
      const check = () => checkSettings(version, config, phase, pin);
      check();
      assert.throws(() => checkSettings(version, config, pinned ? "bootstrap" : "pinned", pin));
      assert.throws(() => checkSettings(version, config, phase, "0".repeat(64)));
      if (name === "scope-ferry") {
        const target = version.bindings.find(b => b.name === "BACKEND");
        assert.equal(check().gatewayProps, "matched");
        delete target.props;
        delete target.environment;
        assert.equal(check().gatewayProps, "unreported");
      }
      if (name === "backend") {
        delete version.exports;
        delete version.compatibility_flags;
        check();
        version.exports = null;
        assert.throws(check);
        delete version.exports;
        version.compatibility_flags = ["nodejs_compat"];
        assert.throws(check);
        delete version.compatibility_flags;
      }
      version.resources = { script: { compatibility_date: version.compatibility_date, compatibility_flags: version.compatibility_flags } };
      delete version.compatibility_date;
      delete version.compatibility_flags;
      check();
      version.env = Object.fromEntries(version.bindings.map(({ name, ...binding }) => [name, binding]));
      check();
      version.env.EXTRA = { type: "secret_text" };
      assert.throws(check);
      delete version.env.EXTRA;
      version.env[version.bindings[0].name].type = "plain_text";
      assert.throws(check);
      delete version.env;
      version.bindings.push({ name: "PROGRAMS_VERIFIED", type: "secret_text" });
      assert.throws(check);
    }
  }
});

test("provider settings reject conflicting metadata and any unreviewed binding or export", () => {
  const config = privateDescriptor("scope-ferry", false, privateConfig("scope-ferry"));
  for (const change of [
    v => { delete v.compatibility_date; },
    v => { v.compatibility_date = "2026-01-01"; },
    v => { v.compatibility_flags.pop(); },
    v => { v.compatibility_flags.push("nodejs_compat"); },
    v => { v.resources = { script: { compatibility_date: "2026-01-01", compatibility_flags: v.compatibility_flags } }; },
    v => { v.resources = { script: { bindings: [] } }; },
    v => { v.exports = {}; },
    v => { v.exports.other = {}; },
    v => { v.exports.ScopeFerryAuthority.storage = "other"; },
    v => { v.exports.ScopeFerryAuthority.type = "service"; },
    v => v.bindings.pop(),
    v => v.bindings.push(v.bindings[0]),
    v => v.bindings.push({ name: "LOADER", type: "worker_loader" }),
    v => v.bindings.push({ name: "OTHER", type: "secret_text" }),
    (_, b) => { b.ISSUER.type = "plain_text"; },
    (_, b) => { b.ISSUER.text = "unexpected"; },
    (_, b) => { b.BROKER.namespace_id = "a".repeat(32); },
    (_, b) => { b.BROKER.class_name = "M365Broker"; },
    (_, b) => { b.BROKER.script_name = "other"; },
    (_, b) => { b.ENTRA_OIDC.audience = "other"; },
    (_, b) => { b.BACKEND_OIDC.alg = "other"; },
    (_, b) => { b.BACKEND.type = "dispatch_namespace"; },
    (_, b) => { b.BACKEND.service = "other"; },
    (_, b) => { b.BACKEND.environment = "preview"; },
    (_, b) => { b.BACKEND.entrypoint = "other"; },
    (_, b) => { b.BACKEND.props.gateway = "other"; },
  ]) {
    const version = settings("scope-ferry");
    change(version, Object.fromEntries(version.bindings.map(b => [b.name, b])));
    assert.throws(() => checkSettings(version, config, "pinned", namespacePin));
  }
});

test("approval binds the exact expanded snapshot, scope union and policy", async () => {
  const { releasePolicy } = await import("../../apps/m365/scripts/release-policy.mjs");
  const { snapshotFingerprint, scopeFingerprint, policyFingerprint } = releasePolicy();
  const expected = { snapshotFingerprint, scopeFingerprint, policyFingerprint };
  const approval = Object.values(expected).join(".");
  assert.deepEqual(await approvedPolicy("expanded", approval), expected);
  for (const key of Object.keys(expected)) {
    const altered = { ...expected, [key]: "0".repeat(64) };
    await assert.rejects(approvedPolicy("expanded", Object.values(altered).join(".")));
  }
  await assert.rejects(approvedPolicy("expanded", "-"));
  await assert.rejects(approvedPolicy("mail", approval));
  assert.deepEqual(await approvedPolicy("mail", "-"), {});
});

const programs = { seal: PROGRAM_SEAL, monthlyLimit: "17" };

function programConfig(limit = programs.monthlyLimit) {
  return {
    ...privateConfig("m365", true),
    worker_loaders: [{ binding: "LOADER" }],
    vars: { PROGRAMS_VERIFIED: PROGRAM_SEAL, PROGRAMS_MONTHLY_LIMIT: limit },
  };
}

test("only the expanded edition can use an independently approved sealed Loader and exact UTC allowance", () => {
  for (const monthlyLimit of ["1", "17", "1000"]) {
    const config = privateDescriptor("m365", true, programConfig(monthlyLimit), { ...programs, monthlyLimit });
    assert.deepEqual(config.env.LOADER, { type: "worker-loader" });
    assert.deepEqual(config.env.PROGRAMS_VERIFIED, { type: "text", value: PROGRAM_SEAL });
    assert.deepEqual(config.env.PROGRAMS_MONTHLY_LIMIT, { type: "text", value: monthlyLimit });
  }
  for (const name of Object.keys(reviewed)) {
    assert.throws(() => privateDescriptor(name, false, privateConfig(name), programs));
  }
  assert.throws(() => privateDescriptor("m365", true, programConfig()));
  assert.throws(() => privateDescriptor("m365", true, privateConfig("m365", true), programs));
  for (const change of [
    c => { delete c.worker_loaders; },
    c => { c.worker_loaders[0].binding = "OTHER"; },
    c => c.worker_loaders.push({ binding: "OTHER" }),
    c => { delete c.vars; },
    c => { delete c.vars.PROGRAMS_MONTHLY_LIMIT; },
    c => { delete c.vars.PROGRAMS_VERIFIED; },
    c => { c.vars.EXTRA = "other"; },
    c => { c.vars.PROGRAMS_MONTHLY_LIMIT = "18"; },
    c => { c.vars.PROGRAMS_VERIFIED = PROGRAM_WASM_SHA256; },
  ]) {
    const config = programConfig();
    change(config);
    assert.throws(() => privateDescriptor("m365", true, config, programs));
  }
  for (const monthlyLimit of ["0", "01", "1001", "-1", "17.0", 17, null, undefined]) {
    assert.throws(() => privateDescriptor("m365", true, programConfig(monthlyLimit), { ...programs, monthlyLimit }));
  }
  for (const seal of [PROGRAM_WASM_SHA256, ...[0, 1].map(i => PROGRAM_SEAL.split(".").with(i, "0".repeat(64)).join("."))]) {
    const config = programConfig();
    config.vars.PROGRAMS_VERIFIED = seal;
    assert.throws(() => privateDescriptor("m365", true, config, { ...programs, seal }));
  }
});

test("activation requires pinned readback and bootstrap never accepts a program approval", () => {
  const review = (...args) => reviewOptions("verify", "expanded", args);
  const version = "00000000-1111-4222-8333-444444444444";
  const pins = ["--programs", PROGRAM_SEAL, "17"];
  const bootstrap = [version, "bootstrap", namespacePin];
  const pinned = [version, "pinned", namespacePin];
  const activation = ["--activation", "a".repeat(64)];
  assert.equal(review().purpose, "artifact");
  assert.equal(review(...bootstrap).purpose, "bootstrap");
  assert.equal(review(...pinned).purpose, "pinned-readback");
  assert.equal(review(...pinned, ...activation).purpose, "activation");
  assert.deepEqual(reviewOptions("prepare", "expanded", pins).programs, programs);
  assert.deepEqual(review(...pinned, ...pins, ...activation).programs, programs);
  for (const args of [
    activation, pinned.concat("--activation"), bootstrap.concat(activation), bootstrap.concat(pins),
    pins.concat(activation), pins.concat(pins), pins.slice(0, 2), ["--programs", PROGRAM_SEAL, "0"],
  ]) assert.throws(() => review(...args));
  assert.throws(() => reviewOptions("prepare", "expanded", pinned));
  for (const edition of ["mail", "scope-ferry", "backend"]) assert.throws(() => reviewOptions("verify", edition, pins));
});

function programSettings() {
  const version = settings("m365");
  version.bindings.push(
    { name: "LOADER", type: "worker_loader" },
    { name: "PROGRAMS_VERIFIED", type: "plain_text", text: PROGRAM_SEAL },
    { name: "PROGRAMS_MONTHLY_LIMIT", type: "plain_text", text: programs.monthlyLimit },
  );
  return version;
}

test("program readback requires an exact Worker Loader, full seal and reviewed decimal limit in plain text", () => {
  const config = privateDescriptor("m365", true, programConfig(), programs);
  const verify = version => checkSettings(version, config, "pinned", namespacePin);
  verify(programSettings());
  assert.throws(() => checkSettings(programSettings(), config, "bootstrap", namespacePin));
  assert.throws(() => checkSettings(programSettings(), privateDescriptor("m365", true, privateConfig("m365", true)), "pinned", namespacePin));
  for (const name of ["LOADER", "PROGRAMS_VERIFIED", "PROGRAMS_MONTHLY_LIMIT"]) {
    const version = programSettings();
    version.bindings = version.bindings.filter(b => b.name !== name);
    assert.throws(() => verify(version));
  }
  for (const change of [
    b => { b.LOADER.type = "service"; },
    b => { b.LOADER.props = {}; },
    b => { b.PROGRAMS_VERIFIED.type = "secret_text"; },
    b => { b.PROGRAMS_VERIFIED.text = PROGRAM_WASM_SHA256; },
    b => { delete b.PROGRAMS_MONTHLY_LIMIT.text; },
    b => { b.PROGRAMS_MONTHLY_LIMIT.text = "18"; },
    b => { b.PROGRAMS_MONTHLY_LIMIT.text = 17; },
  ]) {
    const version = programSettings();
    change(Object.fromEntries(version.bindings.map(b => [b.name, b])));
    assert.throws(() => verify(version));
  }
});

test("activation pins the Worker envelope separately and refuses operational drift", t => {
  const { scratch } = fixture(t);
  const config = privateDescriptor("m365", true, programConfig(), programs);
  const dir = join(scratch, "m365");
  renameSync(join(dir, "index.js"), join(dir, "release.js"));
  const version = {
    ...programSettings(), main_module: "release.js", usage_model: "standard", urls: [],
    id: "00000000-1111-4222-8333-444444444444",
    modules: ["release.js", wasmName].map(name => ({
      name, content_type: name === wasmName ? "application/wasm" : "application/javascript+module",
      content_base64: readFileSync(join(dir, name)).toString("base64"),
    })),
  };
  version.env = Object.fromEntries(version.bindings.map(({ name, ...binding }) => [name, binding]));
  const worker = {
    id: "test-worker", name: config.name, logpush: false, tail_consumers: [],
    subdomain: { enabled: false, previews_enabled: false },
    observability: { enabled: false, logs: { enabled: false, destinations: [] }, traces: { enabled: false, destinations: [] } },
    references: {
      domains: [], workers: [], dispatch_namespace_outbounds: [], queues: [],
      durable_objects: [{ worker_name: config.name, worker_id: "test-worker", namespace_id: namespaceID }],
    },
  };
  const workerPin = createHash("sha256").update(worker.id).digest("hex");
  const check = (raw, phase = "pinned") => checkVersion(Buffer.from(raw), version.id, dir, config, phase, namespacePin, workerPin);
  const raw = JSON.stringify({ worker, version });
  assert.equal(check(raw).workerIdSHA256, workerPin);
  assert.throws(() => check(raw, "bootstrap"));
  assert.throws(() => check(JSON.stringify(version)));
  assert.throws(() => check('{"worker":{},' + raw.slice(1)));
  for (const change of [
    w => { w.id = "other"; },
    w => { w.name = "other"; },
    w => { w.logpush = true; },
    w => { w.placement = { mode: "smart" }; },
    w => { w.tail_consumers = [{ service: "other" }]; },
    w => { w.subdomain.previews_enabled = true; },
    w => { w.observability.logs.enabled = true; },
    w => { w.observability.traces.destinations.push("other"); },
    w => { w.references.queues = ["other"]; },
    w => { w.references.domains = [{ hostname: "unexpected.example.org" }]; },
    w => { w.references.durable_objects[0].namespace_id = "other"; },
    (_, v) => { delete v.env; },
    (_, v) => { delete v.usage_model; },
    (_, v) => { v.env.PROGRAMS_MONTHLY_LIMIT.text = "18"; },
  ]) {
    const input = JSON.parse(raw);
    change(input.worker, input.version);
    assert.throws(() => check(JSON.stringify(input)));
  }
});
