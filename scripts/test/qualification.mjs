// Offline comparison of the closed synthetic build. The caller supplies the archive SHA.
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { lstatSync, readdirSync, readFileSync } from "node:fs";
import { join, resolve } from "node:path";
import { isDeepStrictEqual } from "node:util";
import { buildSync } from "esbuild";
import { parseUniqueJSON } from "../../packages/broker/src/body.ts";

const oidc = audience => ({ type: "oidc-token", audience, alg: "RS256" });
const text = value => ({ type: "text", value });
const flags = ["nodejs_compat", "fetch_redirect_error"];
const context = { buildContext: { isPreview: false, mode: "production" } };
const base = ".cloudflare/output/v1";
const worker = base + "/workers/default";
const modulePath = worker + "/bundle/index.js";
export const wasmName = "492d068f81fe892077a264ee934a00bbf9f75451-quickjs.wasm";
const wasmSha = "c0334a6e0ec027a03b78c63688ea17630266b60d38b369dbf3d6307a41005dcb";
const wasmPath = worker + "/bundle/" + wasmName;

function expected(name, broker, compatibilityFlags, settings = {}) {
  const modules = { "index.js": { type: "esm" } };
  if (name === "m365mcp") modules[wasmName] = { type: "wasm" };
  return {
    name, compatibilityDate: "2026-12-17", compatibilityFlags,
    workersDev: false, previewUrls: false, domains: [],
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
  m365: {
    ...expected("m365mcp", "M365Broker", [...flags, "rpc_dispose_cancels_call", "enable_abortsignal_rpc", "request_signal_passthrough"]),
    observability: { enabled: false },
  },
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
  const code = source.replace(/\n\/\/# sourceMappingURL=index\.js\.map\s*$/, "");
  assert(!/sourceMappingURL|sourcesContent|["']mappings["']\s*:|data:application\/json/i.test(code), "Embedded map or source material");
  const { metafile } = buildSync({
    stdin: { contents: code }, format: "esm", bundle: true, external: ["*"], write: false, metafile: true, logLevel: "silent",
    // Computed imports have no entry in the metafile.
    logOverride: { "unsupported-dynamic-import": "error", "unsupported-require-call": "error" },
  });
  const [module] = Object.values(metafile.outputs);
  assert.deepEqual(module.exports.sort(), ["default", ...Object.keys(config.exports)].sort(), "Worker export drift");
  const imports = Object.values(metafile.inputs)[0].imports;
  const allowed = ["cloudflare:workers", "node:crypto", "node:buffer"];
  if (config === reviewed.m365) allowed.push("node:zlib");
  if (config.manifest.modules[wasmName]) {
    const path = "./" + wasmName;
    allowed.push(path);
    assert.equal(imports.filter(i => i.path === path).length, 1, "Expected one metered WASM import");
    assert.deepEqual([...code.matchAll(/^import [\w$]+ from "([^"]+\.wasm)";$/gm)].map(m => m[1]), [path]);
  }
  assert(imports.every(i => i.kind === "import-statement" && allowed.includes(i.path)),
    "Unexpected module import");
}

const hash = bytes => createHash("sha256").update(bytes).digest("hex");

export function qualify(uploadRoot, privateRoot, commit) {
  assert(typeof commit === "string" && /^[a-f0-9]{40}$/.test(commit), "Expected full archive commit SHA");
  const names = Object.keys(reviewed);
  const each = files => names.flatMap(name => files.map(file => name + "/" + file));
  inventory(resolve(uploadRoot), [...each([base + "/config.json", worker + "/worker.config.json", modulePath]), "m365/" + wasmPath]);
  inventory(resolve(privateRoot), [...each(["index.js", "index.js.map", "README.md"]), "m365/" + wasmName]);
  const artifacts = {};
  for (const [name, config] of Object.entries(reviewed)) {
    const read = file => readFileSync(join(uploadRoot, name, file));
    const root = read(base + "/config.json");
    const settings = read(worker + "/worker.config.json");
    assert(isDeepStrictEqual(parseUniqueJSON(root.toString()), context), name + " build context drift");
    assert(isDeepStrictEqual(parseUniqueJSON(settings.toString()), config), name + " configuration drift");
    const bytes = read(modulePath);
    assert(bytes.equals(readFileSync(join(privateRoot, name, "index.js"))), name + " bundle mismatch");
    checkModule(bytes, config);
    if (name === "m365") {
      const wasm = read(wasmPath);
      assert.equal(hash(wasm), wasmSha, "Unexpected metered WASM");
      assert(wasm.equals(readFileSync(join(privateRoot, name, wasmName))), "Private WASM mismatch");
    }
    artifacts[name] = { module: hash(bytes), ...(name === "m365" && { wasm: wasmSha }), workerConfig: hash(settings), rootConfig: hash(root) };
  }
  return { commit, artifacts };
}

if (import.meta.main) {
  if (process.argv.length !== 5) throw Error("Usage: node scripts/test/qualification.mjs <upload-root> <private-root> <pinned SHA>");
  try {
    console.log(JSON.stringify(qualify(...process.argv.slice(2)), null, 2));
  } catch {
    console.error("Offline artifact qualification failed");
    process.exitCode = 1;
  }
}
