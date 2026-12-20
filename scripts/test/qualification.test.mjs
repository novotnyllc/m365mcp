import assert from "node:assert/strict";
import { mkdirSync, mkdtempSync, renameSync, rmSync, symlinkSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { test } from "node:test";
import { qualify, reviewed } from "./qualification.mjs";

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
    module(name, Object.keys(config.exports).map(key => "export class " + key + " {}").join("") +
      "export default {};\n//# sourceMappingURL=index.js.map\n");
  }
  return { root, upload, scratch, put, worker, module, run: (pin = sha) => qualify(upload, scratch, pin) };
}

test("closed prebuilt tree matches private modules, with private maps allowed", t => {
  const { run } = fixture(t);
  const result = run();
  assert.equal(result.commit, sha);
  assert.deepEqual(Object.keys(result.artifacts).sort(), ["backend", "m365", "scope-ferry"]);
  assert.match(result.artifacts.m365.module, /^[0-9a-f]{64}$/);
  assert.throws(() => run("HEAD"));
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
