import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import test from "node:test";
import { inputs, stage } from "./audit.ts";

test("catalog inputs use reviewed HTTPS revisions and immutable CSDL blobs", () => {
  assert.deepEqual(inputs.map(i => i.name), ["v1.0.yaml", "v1.0-Prod.csdl", "beta.yaml", "beta-Prod.csdl", "docs.tar.gz"]);
  for (const input of inputs) {
    const url = new URL(input.url);
    assert(url.protocol === "https:" && !url.username && !url.password && !url.search && !url.hash);
    assert.equal(url.host, input.name === "docs.tar.gz" ? "codeload.github.com" : "raw.githubusercontent.com");
    assert.match(url.pathname, /\/[0-9a-f]{40}(?:\/|$)/);
    assert.match(input.pin.sha256, /^[0-9a-f]{64}$/);
    if (input.name.endsWith(".csdl")) assert(url.pathname.endsWith("/schemas/" + input.name) && input.pin.blob);
  }
});

test("verified local inputs skip downloads and invalid cache or download bytes never reach replay", async () => {
  const cache = mkdtempSync(join(tmpdir(), "catalog-cache-"));
  const out = mkdtempSync(join(tmpdir(), "catalog-stage-"));
  try {
    const bytes = Buffer.from("example");
    const pin = { sha256: createHash("sha256").update(bytes).digest("hex") };
    const item = { name: "test.yaml", url: "https://example.invalid", pin };
    const other = { ...item, name: "other.yaml" };
    const fail = async () => assert.fail("unexpected download");
    await assert.rejects(stage(item, out, cache), /missing offline/);
    await assert.rejects(stage(item, out, cache, async () => Buffer.from("bad")), /SHA-256/);
    writeFileSync(join(cache, item.name), "bad cache");
    await assert.rejects(stage(item, out, cache, fail), /SHA-256/);
    writeFileSync(join(cache, item.name), bytes);
    await assert.rejects(stage({ ...item, pin: { ...pin, blob: "invalid" } }, out, cache, fail), /blob mismatch/);
    assert(!existsSync(join(out, item.name)));
    await stage(item, out, cache, fail);
    await stage(other, out, cache, async () => bytes);
    for (const input of [item, other]) assert.deepEqual(readFileSync(join(out, input.name)), bytes);
    assert(!existsSync(join(cache, other.name)));
  } finally {
    for (const dir of [cache, out]) rmSync(dir, { recursive: true, force: true });
  }
});
