import assert from "node:assert/strict";
import test from "node:test";
import { booleanFunctions } from "../src/boolean-functions.ts";
import { dateFunctions } from "../src/date-functions.ts";
import { numericFunctions } from "../src/numeric-functions.ts";

const names = Object.keys(dateFunctions);
const flags = ["calcMethod", "method"];

test("the date function list is closed, frozen and free of inherited names", () => {
  assert.equal(names.length, 44);
  assert.equal(Object.getPrototypeOf(dateFunctions), null);
  assert.ok(Object.isFrozen(dateFunctions));
  assert.ok(names.every(name => Object.isFrozen(dateFunctions[name])));
  assert.equal(dateFunctions.constructor, undefined);
  assert.throws(() => { (dateFunctions as Record<string, readonly string[]>).today = []; }, TypeError);
  assert.throws(() => { (dateFunctions.date as string[]).push("extra"); }, TypeError);
});

test("names and arguments keep the exact metadata spelling and order", () => {
  assert.deepEqual(dateFunctions.accrInt,
    ["issue", "firstInterest", "settlement", "rate", "par", "frequency", "basis", "calcMethod"]);
  assert.deepEqual(dateFunctions.oddFPrice,
    ["settlement", "maturity", "issue", "firstCoupon", "rate", "yld", "redemption", "frequency", "basis"]);
  assert.deepEqual(dateFunctions.days, ["endDate", "startDate"]);
  assert.deepEqual(dateFunctions.days360, ["startDate", "endDate", "method"]);
  assert.deepEqual(dateFunctions.date, ["year", "month", "day"]);
  assert.deepEqual(dateFunctions.eoMonth, ["startDate", "months"]);
  assert.deepEqual(dateFunctions.isoWeekNum, ["date"]);
  assert.deepEqual(dateFunctions.weekNum, ["serialNumber", "returnType"]);
  assert.equal(dateFunctions.eomonth, undefined);
  assert.equal(dateFunctions.DATE, undefined);
  assert.equal(dateFunctions.weeknum, undefined);
});

test("every function is separate from the other lists and has plainly named arguments", () => {
  for (const name of names) {
    const list = dateFunctions[name]!;
    assert.equal(numericFunctions[name], undefined, name);
    assert.equal(booleanFunctions[name], undefined, name);
    assert.match(name, /^[a-z][A-Za-z0-9]*$/, name);
    assert.ok(list.length >= 1 && list.length <= 9, name);
    assert.equal(new Set(list.map(item => item.toLowerCase())).size, list.length, name);
    for (const item of list) {
      assert.match(item, /^[a-z][A-Za-z0-9]*$/, name);
      assert.ok(!["driveId", "driveItemId", "value", "error"].includes(item), name);
    }
  }
});

test("only accrInt and days360 take a true or false argument", () => {
  const marked = names.filter(name => dateFunctions[name]!.some(item => flags.includes(item)));
  assert.deepEqual(marked, ["accrInt", "days360"]);
  assert.equal(dateFunctions.accrInt!.at(-1), "calcMethod");
  assert.equal(dateFunctions.days360!.at(-1), "method");
});

test("functions that read the clock, parse text or take a list stay out", () => {
  for (const name of ["now", "today", "datevalue", "timevalue", "networkDays", "networkDays_Intl", "workDay",
    "workDay_Intl", "xirr", "xnpv", "text", "rand"]) {
    assert.equal(dateFunctions[name], undefined, name);
  }
});
