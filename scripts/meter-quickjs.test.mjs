import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { readFile } from "node:fs/promises";
import test from "node:test";
import { PROGRAM_WASM_SHA256 } from "../apps/m365/src/program-version.ts";
import { meterQuickJS } from "./meter-quickjs.mjs";

test("the build rejects even a single-byte change to the upstream interpreter", async () => {
  const original = await readFile(new URL(import.meta.resolve("@jitl/quickjs-wasmfile-release-sync/wasm")));
  original[original.length - 1] ^= 1;
  await assert.rejects(meterQuickJS(original), assert.AssertionError);
});

test("the activation digest names the exact metered interpreter", async () => {
  const original = await readFile(new URL(import.meta.resolve("@jitl/quickjs-wasmfile-release-sync/wasm")));
  const digest = createHash("sha256").update(await meterQuickJS(original)).digest("hex");
  assert.equal(digest, PROGRAM_WASM_SHA256);
});
