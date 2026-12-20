import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import test from "node:test";
import { meterQuickJS } from "./meter-quickjs.mjs";

test("the build rejects even a single-byte change to the upstream interpreter", async () => {
  const original = await readFile(new URL(import.meta.resolve("@jitl/quickjs-wasmfile-release-sync/wasm")));
  original[original.length - 1] ^= 1;
  await assert.rejects(meterQuickJS(original), assert.AssertionError);
});
