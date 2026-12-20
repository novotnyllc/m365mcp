import assert from "node:assert/strict";
import test from "node:test";
import { reads } from "../../src/reads/excel.ts";

test("Excel exposes no read until file, session and worksheet ID boundaries can be enforced", () => {
  assert.equal(reads.length, 0);
  assert.equal(Object.isFrozen(reads), true);
});
