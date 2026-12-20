import assert from "node:assert/strict";
import test from "node:test";
import { build } from "esbuild";
import { convertV4MiniflareOptions, Miniflare, Response } from "miniflare";
import { createDocument } from "../src/documents.ts";

test("the Workers bundle edits without network and enforces the native inflation ceiling", async t => {
  const { outputFiles } = await build({
    bundle: true, format: "esm", external: ["node:*"], write: false,
    stdin: { resolveDir: import.meta.dirname, contents: `
      import { updateDocument, readDocument } from "../src/documents.ts";
      import { inflateRawSync, deflateRawSync } from "node:zlib";
      export default {
        async fetch(request) {
          const bytes = new Uint8Array(await request.arrayBuffer());
          const bomb = deflateRawSync(new Uint8Array(65536));
          let limited = false;
          try { inflateRawSync(bomb, { maxOutputLength: 64, info: true }); }
          catch { limited = true; }
          const result = updateDocument("pptx", bytes, "Before", "After");
          return Response.json({ limited, ...readDocument("pptx", result) });
        }
      };
    ` },
  });
  let outbound = 0;
  const runtime = new Miniflare(convertV4MiniflareOptions({
    cf: false, host: "127.0.0.1", workers: [{
      name: "documents", modules: true, script: outputFiles[0].text,
      compatibilityDate: "2026-12-17", compatibilityFlags: ["nodejs_compat"],
      outboundService() { outbound++; return new Response(null, { status: 403 }); },
    }],
  }));
  t.after(async () => { await runtime.dispose(); assert.equal(outbound, 0); });
  const response = await runtime.dispatchFetch("https://fixture.invalid/", {
    method: "POST", body: createDocument("pptx", "Before"),
  });
  assert.deepEqual(await response.json(), {
    limited: true, format: "pptx", source: "slide text", text: "After", truncated: false,
  });
});
