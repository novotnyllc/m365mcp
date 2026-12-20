import assert from "node:assert/strict";
import { readFileSync, mkdirSync, mkdtempSync, renameSync, rmSync, symlinkSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { test } from "node:test";
import { PROGRAM_WASM_SHA256 } from "../../apps/m365/src/program-version.ts";
import { meterQuickJS } from "../meter-quickjs.mjs";
import { qualify, reviewed, wasmName } from "./qualification.mjs";

const wasm = await meterQuickJS(readFileSync(new URL(import.meta.resolve("@jitl/quickjs-wasmfile-release-sync/wasm"))));
const sha = "a".repeat(40);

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
  return { root, upload, scratch, put, worker, module, run: (pin = sha) => qualify(upload, scratch, pin) };
}

test("closed prebuilt tree matches private modules, with private maps allowed", t => {
  const { run } = fixture(t);
  const result = run();
  assert.equal(result.commit, sha);
  assert.equal(result.artifacts.m365.wasm, PROGRAM_WASM_SHA256);
  assert.deepEqual(Object.keys(result.artifacts).sort(), ["backend", "m365", "scope-ferry"]);
  assert.match(result.artifacts.m365.module, /^[0-9a-f]{64}$/);
  assert.throws(() => run("HEAD"));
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
