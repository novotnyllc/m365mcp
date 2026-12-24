import assert from "node:assert/strict";
import { createHash, randomBytes } from "node:crypto";
import { readFileSync } from "node:fs";
import { createServer, get } from "node:http";
import test from "node:test";
import { Miniflare, convertV4MiniflareOptions } from "miniflare";
import { buildWorker } from "../../../scripts/guest.mjs";

const config = JSON.parse(readFileSync(new URL("../wrangler.jsonc", import.meta.url), "utf8"));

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
    const known = !["/unknown", "/broken", "/echo"].includes(request.url);
    response.writeHead(200, { "content-type": "application/pdf", ...(known && { "content-length": request.url === "/known-echo" ? 6 : file.length }) });
    if (request.url === "/short" || request.url === "/broken") {
      response.write(file.subarray(0, 1024 * 1024), () => setTimeout(() => response.destroy(), 100));
    } else if (request.url.endsWith("echo")) {
      response.write("bea", () => setTimeout(() => response.end("rer"), 100));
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
      name: "fixture", modules, compatibilityDate: config.compatibility_date,
      compatibilityFlags: config.compatibility_flags,
      durableObjects: { DO: { className: "Authority", useSQLite: true } },
      bindings: { UPSTREAM: "http://127.0.0.1:" + upstream.address().port },
    }],
  }));
  t.after(() => runtime.dispose());
  const base = await runtime.ready;
  const read = path => new Promise((resolve, reject) => {
    let received = 0;
    const fail = error => reject(Object.assign(error, { received }));
    get(new URL(path, base), async response => {
      const hash = createHash("sha256");
      try {
        for await (const chunk of response) {
          received += chunk.length;
          hash.update(chunk);
        }
        resolve({ length: response.headers["content-length"], hash: hash.digest("hex") });
      } catch (error) { fail(error); }
    }).on("error", fail);
  });
  const hash = createHash("sha256").update(file).digest("hex");
  assert.deepEqual(await read("/known"), { length: String(file.length), hash });
  assert.deepEqual(await read("/unknown"), { length: undefined, hash });
  await assert.rejects(read("/short"));
  await assert.rejects(read("/broken"), ({ received }) => received > 0);
  // The credential of this fixture, divided between two parts.
  await assert.rejects(read("/echo"), { received: 0 });
  await assert.rejects(read("/known-echo"), { received: 0 });
  assert.ok(config.compatibility_flags.includes("global_fetch_strictly_public"));
});
