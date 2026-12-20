import assert from "node:assert/strict";
import test from "node:test";
import { numericFunctions } from "../src/numeric-functions.ts";

const names = Object.keys(numericFunctions);

test("the numeric function list is closed, frozen and free of inherited names", () => {
  assert.equal(names.length, 116);
  assert.equal(Object.getPrototypeOf(numericFunctions), null);
  assert.ok(Object.isFrozen(numericFunctions));
  assert.ok(names.every(name => Object.isFrozen(numericFunctions[name])));
  assert.equal(numericFunctions.constructor, undefined);
  assert.equal(numericFunctions.toString, undefined);
  assert.throws(() => { (numericFunctions as Record<string, readonly string[]>).sum = ["number"]; }, TypeError);
  assert.throws(() => { (numericFunctions.pmt as string[]).push("extra"); }, TypeError);
});

test("names and arguments keep the exact metadata spelling and order", () => {
  assert.deepEqual(numericFunctions.pmt, ["rate", "nper", "pv", "fv", "type"]);
  assert.deepEqual(numericFunctions.beta_Inv, ["probability", "alpha", "beta", "A", "B"]);
  assert.deepEqual(numericFunctions.erf_Precise, ["X"]);
  assert.deepEqual(numericFunctions.atan2, ["xNum", "yNum"]);
  assert.deepEqual(numericFunctions.binom_Dist_Range, ["trials", "probabilityS", "numberS", "numberS2"]);
  assert.equal(numericFunctions.PMT, undefined);
  assert.equal(numericFunctions.beta_inv, undefined);
});

test("every function has one to six distinct, plainly named arguments", () => {
  for (const name of names) {
    const list = numericFunctions[name]!;
    assert.match(name, /^[a-z][A-Za-z0-9]*(?:_[A-Z0-9][A-Za-z0-9]*)*$/, name);
    assert.ok(list.length >= 1 && list.length <= 6, name);
    assert.equal(new Set(list.map(item => item.toLowerCase())).size, list.length, name);
    for (const item of list) {
      assert.match(item, /^[A-Za-z][A-Za-z0-9]*$/, name);
      assert.ok(!["driveId", "driveItemId", "value", "error"].includes(item), name);
    }
  }
});

test("functions with boolean, text, date, range or changing inputs or results stay out", () => {
  for (const name of ["isEven", "isOdd", "decimal", "vlookup", "sum", "now", "today", "rand", "randBetween", "pi",
    "text", "dollar", "date", "edate", "norm_Dist", "concatenate", "if"]) {
    assert.equal(numericFunctions[name], undefined, name);
  }
});
