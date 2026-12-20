import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { createRequire } from "node:module";
import { resolve } from "node:path";
import { build } from "esbuild";
import { PROGRAM_SEAL } from "../apps/m365/src/program-version.ts";
import { meterQuickJS } from "./meter-quickjs.mjs";

const app = resolve(import.meta.dirname, "../apps/m365");
const require = createRequire(resolve(app, "package.json"));

async function assemble() {
  const { outputFiles, metafile } = await build({
    absWorkingDir: app, entryPoints: ["src/guest.ts"], bundle: true, write: false, metafile: true,
    format: "esm", platform: "neutral", conditions: ["workerd"], minify: true,
    external: ["cloudflare:workers", "./quickjs.wasm"],
    // The Emscripten fallback must never fetch a binary.
    define: { fetch: "undefined" },
  });
  const [entry] = Object.values(metafile.outputs);
  assert.deepEqual(entry.exports, ["default"]);
  assert(Object.keys(metafile.inputs).some(path => path.endsWith("/emscripten-module.cloudflare.cjs")));
  assert.doesNotMatch(outputFiles[0].text, /\b(?:fetch|eval|Function|import)\s*\(/);
  assert.deepEqual(entry.imports.map(i => [i.kind, i.path]).sort(), [
    ["import-statement", "./quickjs.wasm"], ["import-statement", "cloudflare:workers"],
  ]);
  const wasm = await meterQuickJS(await readFile(require.resolve("@jitl/quickjs-wasmfile-release-sync/wasm")));
  assert(WebAssembly.validate(wasm));
  const hash = bytes => createHash("sha256").update(bytes).digest("hex");
  assert.equal(hash(wasm) + "." + hash(outputFiles[0].text), PROGRAM_SEAL, "Program assets need requalification");
  return { source: "export default " + JSON.stringify(outputFiles[0].text) + ";", wasm };
}

if (import.meta.main) {
  const { source, wasm } = await assemble();
  await mkdir(resolve(app, "dist"), { recursive: true });
  await writeFile(resolve(app, "dist/guest.mjs"), source);
  await writeFile(resolve(app, "dist/quickjs.wasm"), wasm);
}

// Build fixtures in memory so concurrent tests cannot read stale or partially written files.
let assets;
export async function buildWorker(options) {
  const { source, wasm } = await (assets ??= assemble());
  const { outputFiles, metafile } = await build({
    ...options, write: false, bundle: true, format: "esm", metafile: true, external: ["node:*", "cloudflare:*"],
    plugins: [{ name: "guest", setup(builder) {
      builder.onResolve({ filter: /^\.\.\/dist\/guest\.mjs$/ }, () => ({ path: "guest.mjs", namespace: "guest" }));
      builder.onLoad({ filter: /.*/, namespace: "guest" }, () => ({ contents: source, loader: "js" }));
      builder.onResolve({ filter: /^\.\.\/dist\/quickjs\.wasm$/ }, () => ({ path: "./quickjs.wasm", external: true }));
    } }],
  });
  const modules = [{ type: "ESModule", path: "index.js", contents: outputFiles[0].text }];
  if (Object.values(metafile.outputs)[0].imports.some(i => i.path === "./quickjs.wasm")) {
    modules.push({ type: "CompiledWasm", path: "quickjs.wasm", contents: wasm });
  }
  return { modules, metafile };
}
