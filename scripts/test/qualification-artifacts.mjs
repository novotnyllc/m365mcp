// Shape checks shared by synthetic CI and the isolated release rebuild.
import { execFileSync } from "node:child_process";
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { cpSync, lstatSync, mkdirSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import { basename, dirname, join, resolve } from "node:path";
import { isDeepStrictEqual } from "node:util";
import { buildSync } from "esbuild";
import { parseUniqueJSON } from "../../packages/broker/src/body.ts";

const oidc = audience => ({ type: "oidc-token", audience, alg: "RS256" });
const text = value => ({ type: "text", value });
const flags = ["nodejs_compat", "fetch_redirect_error"];
const context = { buildContext: { isPreview: false, mode: "production" } };
const base = ".cloudflare/output/v1";
const worker = base + "/workers/default";
const bundle = worker + "/bundle/";
export const wasmName = "492d068f81fe892077a264ee934a00bbf9f75451-quickjs.wasm";
const wasmSha = "c0334a6e0ec027a03b78c63688ea17630266b60d38b369dbf3d6307a41005dcb";
const wasmPath = bundle + wasmName;

function expected(name, broker, compatibilityFlags, settings = {}) {
  const modules = { "index.js": { type: "esm" } };
  if (name === "m365mcp") modules[wasmName] = { type: "wasm" };
  return {
    name, compatibilityDate: "2026-12-17", compatibilityFlags,
    workersDev: false, previewUrls: false, domains: [], observability: { enabled: false },
    exports: broker ? { [broker]: { type: "durable-object", storage: "sqlite" } } : {},
    env: broker ? {
      BROKER: { type: "durable-object", worker: name, exportName: broker },
      ENTRA_OIDC: oidc("api://AzureADTokenExchange"),
      ...settings,
    } : {},
    manifest: { type: "complete", mainModule: "index.js", modules },
  };
}

export const reviewed = {
  m365: expected("m365mcp", "M365Broker", [...flags, "rpc_dispose_cancels_call", "enable_abortsignal_rpc", "request_signal_passthrough"]),
  "scope-ferry": expected("scope-ferry", "ScopeFerryAuthority", flags, {
    BACKEND: { type: "worker", worker: "scope-ferry-fixture", props: { gateway: "scope-ferry" } },
    BACKEND_OIDC: oidc("urn:scope-ferry:fixture"),
    ISSUER: text("https://scope-ferry.example.invalid"),
    ENTRA_CLIENT_ID: text("11111111-1111-4111-8111-111111111111"),
    BACKEND_APP_ID: text("22222222-2222-4222-8222-222222222222"),
  }),
  backend: expected("scope-ferry-fixture", null, []),
};

// Check each directory before descending, including the supplied roots and empty directories.
function inventory(root, files) {
  assert(lstatSync(root).isDirectory(), "Expected a directory, not a link");
  const names = [...new Set(files.map(file => file.split("/")[0]))];
  assert(isDeepStrictEqual(readdirSync(root).sort(), names.sort()), "Unexpected or missing artifact");
  for (const name of names) {
    const path = join(root, name);
    if (files.includes(name)) assert(lstatSync(path).isFile(), "Expected a regular file");
    else inventory(path, files.filter(f => f.startsWith(name + "/")).map(f => f.slice(name.length + 1)));
  }
}

function checkModule(bytes, config) {
  const source = new TextDecoder("utf-8", { fatal: true }).decode(bytes);
  const suffix = "\n//# sourceMappingURL=" + config.manifest.mainModule + ".map";
  const code = source.trimEnd().endsWith(suffix) ? source.trimEnd().slice(0, -suffix.length) : source;
  assert(!/sourceMappingURL|\bsourcesContent\b|["']mappings["']\s*:|data:application\/json/i.test(code), "Embedded map or source material");
  const { metafile } = buildSync({
    stdin: { contents: code }, format: "esm", bundle: true, external: ["*"], write: false, metafile: true, logLevel: "silent",
    // Computed imports have no entry in the metafile.
    logOverride: { "unsupported-dynamic-import": "error", "unsupported-require-call": "error" },
  });
  const [module] = Object.values(metafile.outputs);
  assert.deepEqual(module.exports.sort(), ["default", ...Object.keys(config.exports)].sort(), "Worker export drift");
  const imports = Object.values(metafile.inputs)[0].imports;
  const allowed = ["cloudflare:workers", "node:crypto", "node:buffer"];
  if (config.manifest.modules[wasmName]) {
    const path = "./" + wasmName;
    allowed.push("node:zlib", path);
    assert.equal(imports.filter(i => i.path === path).length, 1, "Expected one metered WASM import");
    assert.deepEqual([...code.matchAll(/^import [\w$]+ from "([^"]+\.wasm)";$/gm)].map(m => m[1]), [path]);
  }
  assert(imports.every(i => i.kind === "import-statement" && allowed.includes(i.path)),
    "Unexpected module import");
}

const hash = bytes => createHash("sha256").update(bytes).digest("hex");

const parse = bytes => parseUniqueJSON(new TextDecoder("utf-8", { fatal: true, ignoreBOM: true }).decode(bytes));
const uploadFiles = config => [base + "/config.json", worker + "/worker.config.json",
  ...Object.keys(config.manifest.modules).map(name => bundle + name)];
const privateFiles = config => ["README.md", config.manifest.mainModule + ".map", ...Object.keys(config.manifest.modules)];

function check(uploadRoot, privateRoot, config, rebuilt) {
  const read = file => readFileSync(join(uploadRoot, file));
  const root = read(base + "/config.json");
  const settings = read(worker + "/worker.config.json");
  assert(isDeepStrictEqual(parse(root), context), "Build context drift");
  assert(isDeepStrictEqual(parse(settings), config), "Worker configuration drift");
  const bytes = read(bundle + config.manifest.mainModule);
  assert(bytes.equals(readFileSync(join(privateRoot, config.manifest.mainModule))), "Worker bundle mismatch");
  if (rebuilt) assert(bytes.equals(readFileSync(join(rebuilt, config.manifest.mainModule))), "Signed module mismatch");
  checkModule(bytes, config);
  const guest = config.manifest.modules[wasmName];
  if (guest) {
    const wasm = read(wasmPath);
    assert.equal(hash(wasm), wasmSha, "Unexpected metered WASM");
    assert(wasm.equals(readFileSync(join(privateRoot, wasmName))), "Private WASM mismatch");
    if (rebuilt) assert(wasm.equals(readFileSync(join(rebuilt, wasmName))), "Signed WASM mismatch");
  }
  return { module: hash(bytes), ...(guest && { wasm: wasmSha }), workerConfig: hash(settings), rootConfig: hash(root) };
}

export function qualifyShape(uploadRoot, privateRoot) {
  const entries = Object.entries(reviewed);
  const each = files => entries.flatMap(([name, config]) => files(config).map(file => name + "/" + file));
  inventory(resolve(uploadRoot), each(uploadFiles));
  inventory(resolve(privateRoot), each(privateFiles));
  const artifacts = {};
  for (const [name, config] of entries) artifacts[name] = check(join(uploadRoot, name), join(privateRoot, name), config);
  return { shapeOnly: true, artifacts };
}

const projects = { m365: "apps/m365", "scope-ferry": "apps/scope-ferry", backend: "scripts/fixtures/backend" };
const validName = name => typeof name === "string" && /^[a-z][a-z0-9-]{0,61}[a-z0-9]$/.test(name);
const validHost = host => typeof host === "string" && host.length <= 253 &&
  /^(?:[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.)+[a-z]{2,63}$/.test(host);

// Also pin fields absent from the upload descriptor, particularly the original migration.
function templateFor(name) {
  const template = parse(readFileSync(join(projects[name], "wrangler.jsonc")));
  const config = reviewed[name];
  const { BROKER, BACKEND } = config.env;
  const entries = Object.entries(config.env);
  const expectedTemplate = {
    name: config.name, main: BROKER ? "src/index.ts" : "index.ts",
    compatibility_date: config.compatibilityDate,
    workers_dev: false, preview_urls: false, routes: [], observability: config.observability,
    ...(BROKER && {
      compatibility_flags: config.compatibilityFlags,
      oidc_tokens: entries.filter(([, v]) => v.type === "oidc-token").map(([binding, { audience, alg }]) => ({ binding, audience, alg })),
      durable_objects: { bindings: [{ name: "BROKER", class_name: BROKER.exportName }] },
      migrations: [{ tag: "v1", new_sqlite_classes: [BROKER.exportName] }],
    }),
    ...(BACKEND && {
      services: [{ binding: "BACKEND", service: BACKEND.worker, props: BACKEND.props }],
      vars: Object.fromEntries(entries.filter(([, v]) => v.type === "text").map(([key, v]) => [key, v.value])),
    }),
  };
  assert(isDeepStrictEqual(template, expectedTemplate), "Template drift");
  return template;
}

export function privateDescriptor(name, expanded, input) {
  const template = templateFor(name);
  const config = structuredClone(reviewed[name]);
  assert(validName(input.name));
  config.name = template.name = input.name;
  if (config.env.BROKER) config.env.BROKER.worker = input.name;
  template.main = "../" + template.main;
  template.logpush = config.logpush = false;
  if (expanded) {
    assert.equal(name, "m365");
    template.main = "../src/release.ts";
    config.manifest.mainModule = "release.js";
    config.manifest.modules = { "release.js": { type: "esm" }, [wasmName]: { type: "wasm" } };
  }
  if (template.services) {
    const target = input.services[0].service;
    assert(validName(target) && target !== input.name);
    template.services[0].service = config.env.BACKEND.worker = target;
    for (const variable of Object.keys(template.vars)) delete config.env[variable];
    delete template.vars;
  }
  if (input.routes?.length) {
    const hostname = input.routes[0].pattern;
    assert(config.env.BROKER && validHost(hostname));
    template.routes = [{ pattern: hostname, custom_domain: true }];
    config.domains = [{ hostname, production: true, previews: false }];
  }
  assert(isDeepStrictEqual(input, template), "Private configuration drift");
  return config;
}

function assemble(upload, modules, config) {
  const put = (file, bytes) => {
    const path = join(upload, file);
    mkdirSync(dirname(path), { recursive: true });
    writeFileSync(path, bytes, { flag: "wx" });
  };
  put(base + "/config.json", JSON.stringify(context));
  put(worker + "/worker.config.json", JSON.stringify(config));
  for (const name of Object.keys(config.manifest.modules)) put(bundle + name, readFileSync(join(modules, name)));
}

export function compare(output, rebuilt, config, preparing = false) {
  const upload = join(output, "upload");
  const scratch = join(output, "private");
  inventory(output, [
    ...uploadFiles(config).map(path => "upload/" + path),
    ...privateFiles(config).map(path => "private/" + path),
    ...preparing ? [] : ["qualification.json"],
  ]);
  return check(upload, scratch, config, rebuilt);
}

// Version metadata covers the uploaded code and its bindings. Worker routes,
// observability, traffic and the contents of secrets need independent checks.
export function checkSettings(version, config, phase, namespace) {
  assert(["bootstrap", "pinned"].includes(phase));
  const script = version.resources?.script;
  if (script) assert(!["bindings", "exports", "modules"].some(key => key in script), "Ambiguous version metadata");
  const metadata = [version, script].filter(v => v && ("compatibility_date" in v || "compatibility_flags" in v));
  assert(metadata.length);
  // The fixture response omits empty flags and exports. Brokers require both.
  for (const { compatibility_date, compatibility_flags = [] } of metadata) {
    assert(compatibility_date === config.compatibilityDate);
    assert(Array.isArray(compatibility_flags) && isDeepStrictEqual(compatibility_flags.toSorted(), config.compatibilityFlags.toSorted()));
  }
  const { exports = {} } = version;
  assert(isDeepStrictEqual(exports, config.exports));
  const { BROKER, BACKEND } = config.env;
  const secrets = BROKER ? ["BROKER_KEYS", "BROKER_POLICY", "ENTRA_CLIENT_ID", "ISSUER"] :
    ["BACKEND_APP_ID", "BROKER_APP_ID", "INVITED_OID", "TENANT_ID"];
  if (BACKEND) secrets.push("BACKEND_APP_ID");
  if (phase === "pinned") {
    const prefix = BROKER ? "ENTRA" : "BACKEND";
    secrets.push(prefix + "_OIDC_ISSUER", prefix + "_OIDC_SUBJECT");
  }
  assert(Array.isArray(version.bindings));
  const expected = secrets.map(name => ({ name, type: "secret_text" }));
  const find = name => version.bindings.find(b => b.name === name);
  if (BROKER) {
    const { namespace_id, script_name } = find("BROKER");
    assert(typeof namespace_id === "string" && /^[a-f0-9]{32}$/.test(namespace_id) && hash(namespace_id) === namespace);
    expected.push({
      name: "BROKER", type: "durable_object_namespace", namespace_id, class_name: BROKER.exportName,
      ...(script_name !== undefined && { script_name: config.name }),
    });
    for (const name of BACKEND ? ["ENTRA_OIDC", "BACKEND_OIDC"] : ["ENTRA_OIDC"]) {
      const { audience, alg } = config.env[name];
      expected.push({ name, type: "oidc_token", audience, alg });
    }
  } else assert(namespace === "-");
  const summary = { secretCount: secrets.length, ...(BROKER && { namespaceSHA256: namespace }) };
  if (BACKEND) {
    const { environment, props } = find("BACKEND");
    expected.push({
      name: "BACKEND", type: "service", service: BACKEND.worker,
      ...(environment !== undefined && { environment: "production" }),
      ...(props !== undefined && { props: BACKEND.props }),
    });
    summary.gatewayProps = props === undefined ? "unreported" : "matched";
  }
  const byName = (a, b) => a.name < b.name ? -1 : a.name > b.name ? 1 : 0;
  assert(isDeepStrictEqual(version.bindings.toSorted(byName), expected.sort(byName)), "Version binding drift");
  if (version.env !== undefined) {
    const aliases = Object.fromEntries(expected.map(({ name, ...binding }) => [name, binding]));
    assert(isDeepStrictEqual(version.env, aliases), "Conflicting version bindings");
  }
  return summary;
}

export function checkVersion(data, id, rebuilt, config, phase, namespace) {
  const version = parse(data);
  assert(version.id === id && version.main_module === config.manifest.mainModule);
  assert(isDeepStrictEqual(version.urls, []));
  assert(Array.isArray(version.modules));
  assert(isDeepStrictEqual(version.modules.map(m => m.name).sort(), Object.keys(config.manifest.modules).sort()));
  for (const { name, content_type, content_base64 } of version.modules) {
    const mime = name === wasmName ? "application/wasm" : "application/javascript+module";
    assert(content_type === mime && typeof content_base64 === "string");
    const bytes = readFileSync(join(rebuilt, name));
    assert(bytes.toString("base64") === content_base64, "Version module mismatch");
  }
  return checkSettings(version, config, phase, namespace);
}

export async function approvedPolicy(edition, approval) {
  if (edition !== "expanded") {
    assert.equal(approval, "-");
    return {};
  }
  const { releasePolicy } = await import("../../apps/m365/scripts/release-policy.mjs");
  const { snapshotFingerprint, scopeFingerprint, policyFingerprint } = releasePolicy();
  assert(approval === [snapshotFingerprint, scopeFingerprint, policyFingerprint].join("."), "Unapproved policy");
  return { snapshotFingerprint, scopeFingerprint, policyFingerprint };
}

async function rebuild([mode, edition, file, pin, output, approval, version, phase, namespace]) {
  assert(mode === "prepare" || mode === "verify");
  const name = ["mail", "expanded"].includes(edition) ? "m365" : edition;
  const bytes = readFileSync(file);
  assert.equal(hash(bytes), pin);
  const config = privateDescriptor(name, edition === "expanded", parse(bytes));
  const policy = await approvedPolicy(edition, approval);
  const path = resolve(projects[name], "private", basename(file));
  mkdirSync(dirname(path));
  writeFileSync(path, bytes, { flag: "wx" });
  const built = resolve("dist/workers", name);
  execFileSync(process.execPath, ["scripts/guest.mjs"], { stdio: "pipe" });
  execFileSync(process.execPath, [
    resolve("node_modules/wrangler/bin/wrangler.js"), "deploy", "--dry-run", "--config", path, "--outdir", built,
  ], { cwd: projects[name], stdio: "pipe" });
  inventory(built, privateFiles(config));
  if (mode === "prepare") {
    mkdirSync(output);
    cpSync(built, join(output, "private"), { recursive: true });
    assemble(join(output, "upload"), built, config);
  }
  const digests = compare(output, built, config, mode === "prepare");
  const readback = version ? checkVersion(readFileSync(0), version, built, config, phase, namespace) : undefined;
  return { main: config.manifest.mainModule, ...digests, ...policy, readback };
}

if (import.meta.main) {
  try {
    if (process.argv[2] === "shape") {
      const root = resolve("dist/shape");
      const modules = resolve("dist/workers");
      for (const [name, config] of Object.entries(reviewed)) {
        templateFor(name);
        assemble(join(root, name), join(modules, name), config);
      }
      console.log(JSON.stringify(qualifyShape(root, modules)));
    } else {
      console.log(JSON.stringify(await rebuild(process.argv.slice(2))));
    }
  } catch {
    console.error("Artifact check failed");
    process.exitCode = 1;
  }
}
