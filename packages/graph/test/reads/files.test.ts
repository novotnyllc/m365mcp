import assert from "node:assert/strict";
import test from "node:test";
import { reads } from "../../src/reads/files.ts";

test("Files reads expose no route until provisioning and remoteItem boundaries are proven", () => {
  assert.equal(reads.length, 0);
  assert.equal(Object.isFrozen(reads), true);
});
