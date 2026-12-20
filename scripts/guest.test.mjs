import assert from "node:assert/strict";
import { test } from "node:test";
import { Miniflare, convertV4MiniflareOptions } from "miniflare";
import { buildWorker } from "./guest.mjs";

test("the host passes only the bundled entrypoint and a precompiled module to the guest", async t => {
  const { modules } = await buildWorker({ stdin: {
    resolveDir: import.meta.dirname,
    contents: `import { guestModules } from "../apps/m365/src/guest-modules.ts";
      export default { fetch() {
        const files = guestModules();
        return Response.json([Object.keys(files), typeof files["main.js"],
          files["quickjs.wasm"] instanceof WebAssembly.Module]);
      } };`,
  } });
  assert.deepEqual(modules.map(m => m.type), ["ESModule", "CompiledWasm"]);
  const runtime = new Miniflare(convertV4MiniflareOptions({
    cf: false, host: "127.0.0.1", workers: [{
      name: "assembly", modules, compatibilityDate: "2026-12-17",
      outboundService() { throw Error("unexpected request"); },
    }],
  }));
  t.after(() => runtime.dispose());
  const response = await runtime.dispatchFetch("https://fixture.invalid/");
  assert.deepEqual(await response.json(), [["main.js", "quickjs.wasm"], "string", true]);
});
