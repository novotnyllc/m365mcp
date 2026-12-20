import assert from "node:assert/strict";
import test from "node:test";
import { booleanFunctions } from "../src/boolean-functions.ts";
import { numericFunctions } from "../src/numeric-functions.ts";

const names = Object.keys(booleanFunctions);
const flags = ["cumulative", "noSwitch", "logical"];

test("the boolean function list is closed, frozen and free of inherited names", () => {
  assert.equal(names.length, 18);
  assert.equal(Object.getPrototypeOf(booleanFunctions), null);
  assert.ok(Object.isFrozen(booleanFunctions));
  assert.ok(names.every(name => Object.isFrozen(booleanFunctions[name])));
  assert.equal(booleanFunctions.constructor, undefined);
  assert.throws(() => { (booleanFunctions as Record<string, readonly string[]>).and = ["logical"]; }, TypeError);
  assert.throws(() => { (booleanFunctions.not as string[]).push("extra"); }, TypeError);
});

test("names and arguments keep the exact metadata spelling and order", () => {
  assert.deepEqual(booleanFunctions.beta_Dist, ["x", "alpha", "beta", "cumulative", "A", "B"]);
  assert.deepEqual(booleanFunctions.vdb, ["cost", "salvage", "life", "startPeriod", "endPeriod", "factor", "noSwitch"]);
  assert.deepEqual(booleanFunctions.norm_S_Dist, ["z", "cumulative"]);
  assert.deepEqual(booleanFunctions.not, ["logical"]);
  assert.equal(booleanFunctions.NOT, undefined);
  assert.equal(booleanFunctions.norm_dist, undefined);
});

test("every function is separate from the numeric list and has plainly named arguments", () => {
  for (const name of names) {
    const list = booleanFunctions[name]!;
    assert.equal(numericFunctions[name], undefined, name);
    assert.match(name, /^[a-z][A-Za-z0-9]*(?:_[A-Z0-9][A-Za-z0-9]*)*$/, name);
    assert.ok(list.length >= 1 && list.length <= 7, name);
    assert.equal(new Set(list.map(item => item.toLowerCase())).size, list.length, name);
    for (const item of list) {
      assert.match(item, /^[A-Za-z][A-Za-z0-9]*$/, name);
      assert.ok(!["driveId", "driveItemId", "value", "error"].includes(item), name);
    }
  }
});

test("each function has a true or false argument or result, and at most one such argument", () => {
  for (const name of names) {
    const marked = booleanFunctions[name]!.filter(item => flags.includes(item));
    assert.ok(marked.length <= 1, name);
    assert.ok(marked.length === 1 || name === "isEven" || name === "isOdd", name);
  }
});

test("functions with date, text, range or variable inputs or results stay out", () => {
  for (const name of ["accrInt", "days360", "fixed", "and", "or", "xor", "if", "isNumber", "vlookup", "true", "false"]) {
    assert.equal(booleanFunctions[name], undefined, name);
  }
});
