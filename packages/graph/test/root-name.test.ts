import assert from "node:assert/strict";
import test from "node:test";
import { exactRootName, rootName, rootNameSegment } from "../src/root-name.ts";

test("accepts one strict ASCII name and percent-encodes it for a single segment", () => {
  assert.equal(rootName.safeParse("Budget 2026.xlsx").success, true);
  assert.equal(rootNameSegment("Budget 2026.xlsx"), "Budget%202026.xlsx");
});

test("rejects separators, traversal, non-ASCII, control and edge characters", () => {
  for (const bad of ["../x", "a/b", "a\\b", "Café.txt", "bad\u0001", " lead", "trail.", ".hidden", "", "x".repeat(129)]) {
    assert.equal(rootName.safeParse(bad).success, false, JSON.stringify(bad));
    assert.equal(rootNameSegment(bad), undefined);
  }
});

test("exact match only, with no case or spacing aliases", () => {
  assert.equal(exactRootName({ name: "Budget.xlsx" }, "Budget.xlsx"), true);
  assert.equal(exactRootName({ name: "budget.xlsx" }, "Budget.xlsx"), false);
  assert.equal(exactRootName({ name: "Budget .xlsx" }, "Budget.xlsx"), false);
  assert.equal(exactRootName({ name: undefined }, "Budget.xlsx"), false);
});
