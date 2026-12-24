import assert from "node:assert/strict";
import { createHash, randomBytes } from "node:crypto";
import { createServer, get } from "node:http";
import test from "node:test";
import { Miniflare, convertV4MiniflareOptions } from "miniflare";
import { buildWorker } from "../../../scripts/guest.mjs";

const contents = `
import { DurableObject } from "cloudflare:workers";
import { graphDownload } from "@m365mcp/graph/src/transport.ts";
const real = globalThis.fetch;
export class Authority extends DurableObject {
  async fetch(request) {
    const { pathname } = new URL(request.url);
    globalThis.fetch = original => real(this.env.UPSTREAM + pathname, { headers: original.headers, signal: original.signal });
    const grant = { abilities: ["files.read"], dispatch: prepare => prepare("bearer")() };
    return new Response(await graphDownload(grant, { path: "/v1.0/me/drive/items" + pathname }, undefined, request.signal));
  }
}
export default { fetch(request, env) { return env.DO.getByName("test").fetch(request); } };`;

test("the Workers runtime streams a large file unchanged and reports a file that was cut short", async t => {
  const file = randomBytes(25 * 1024 * 1024);
  const upstream = createServer((request, response) => {
    const known = request.url !== "/unknown" && request.url !== "/broken";
    response.writeHead(200, { "content-type": "application/pdf", ...(known && { "content-length": file.length }) });
    if (request.url === "/short" || request.url === "/broken") {
      response.write(file.subarray(0, 1024 * 1024), () => setTimeout(() => response.destroy(), 100));
    } else {
      // Two writes, because Node adds a length to a single one.
      response.write(file.subarray(0, 1024));
      response.end(file.subarray(1024));
    }
  }).listen(0, "127.0.0.1");
  await new Promise(resolve => upstream.once("listening", resolve));
  t.after(() => upstream.close());
  const { modules } = await buildWorker({ stdin: { contents, resolveDir: import.meta.dirname } });
  const runtime = new Miniflare(convertV4MiniflareOptions({
    cf: false, host: "127.0.0.1", workers: [{
      name: "fixture", modules, compatibilityDate: "2026-12-17",
      compatibilityFlags: ["nodejs_compat", "fetch_redirect_error", "request_signal_passthrough"],
      durableObjects: { DO: { className: "Authority", useSQLite: true } },
      bindings: { UPSTREAM: "http://127.0.0.1:" + upstream.address().port },
    }],
  }));
  t.after(() => runtime.dispose());
  const base = await runtime.ready;
  const read = path => new Promise((resolve, reject) => {
    get(new URL(path, base), async response => {
      const hash = createHash("sha256");
      try {
        for await (const chunk of response) hash.update(chunk);
        resolve({ length: response.headers["content-length"], hash: hash.digest("hex") });
      } catch (error) { reject(error); }
    }).on("error", reject);
  });
  const hash = createHash("sha256").update(file).digest("hex");
  assert.deepEqual(await read("/known"), { length: String(file.length), hash });
  assert.deepEqual(await read("/unknown"), { length: undefined, hash });
  await assert.rejects(read("/short"));
  await assert.rejects(read("/broken"));
});
