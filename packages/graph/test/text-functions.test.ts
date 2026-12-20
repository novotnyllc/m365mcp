import assert from "node:assert/strict";
import test from "node:test";
import { booleanFunctions } from "../src/boolean-functions.ts";
import { dateFunctions } from "../src/date-functions.ts";
import { numericFunctions } from "../src/numeric-functions.ts";
import { textFunctions, type TextFunction } from "../src/text-functions.ts";

const names = Object.keys(textFunctions);
const count = (result: TextFunction["result"]) => names.filter(name => textFunctions[name]!.result === result).length;

test("the text function list is closed, frozen and free of inherited names", () => {
  assert.equal(names.length, 54);
  assert.equal(Object.getPrototypeOf(textFunctions), null);
  assert.ok(Object.isFrozen(textFunctions));
  for (const name of names) {
    const entry = textFunctions[name]!;
    assert.ok(Object.isFrozen(entry) && Object.isFrozen(entry.keys) && Object.isFrozen(entry.text), name);
    assert.deepEqual(Object.keys(entry), ["keys", "text", "result"], name);
  }
  assert.equal(textFunctions.constructor, undefined);
  assert.throws(() => { (textFunctions as Record<string, TextFunction>).rept = textFunctions.len!; }, TypeError);
  assert.throws(() => { (textFunctions.len!.keys as string[]).push("extra"); }, TypeError);
  assert.throws(() => { (textFunctions.len!.text as string[]).pop(); }, TypeError);
  assert.throws(() => { (textFunctions.len as { result: string }).result = "text"; }, TypeError);
});

test("names and arguments keep the exact metadata spelling and order", () => {
  assert.deepEqual(textFunctions.replace,
    { keys: ["oldText", "startNum", "numChars", "newText"], text: ["oldText", "newText"], result: "text" });
  assert.deepEqual(textFunctions.find,
    { keys: ["findText", "withinText", "startNum"], text: ["findText", "withinText"], result: "number" });
  assert.deepEqual(textFunctions.numberValue, {
    keys: ["text", "decimalSeparator", "groupSeparator"], text: ["text", "decimalSeparator", "groupSeparator"],
    result: "number",
  });
  assert.deepEqual(textFunctions.convert,
    { keys: ["number", "fromUnit", "toUnit"], text: ["fromUnit", "toUnit"], result: "number" });
  assert.deepEqual(textFunctions.complex, { keys: ["realNum", "iNum", "suffix"], text: ["suffix"], result: "text" });
  assert.deepEqual(textFunctions.imPower, { keys: ["inumber", "number"], text: ["inumber"], result: "text" });
  assert.deepEqual(textFunctions.exact, { keys: ["text1", "text2"], text: ["text1", "text2"], result: "boolean" });
  assert.deepEqual(textFunctions.base, { keys: ["number", "radix", "minLength"], text: [], result: "text" });
  assert.deepEqual(textFunctions.hex2Dec, { keys: ["number"], text: ["number"], result: "number" });
  assert.deepEqual(textFunctions.decimal, { keys: ["number", "radix"], text: ["number"], result: "number" });
  assert.equal(textFunctions.LEN, undefined);
  assert.equal(textFunctions.numbervalue, undefined);
  assert.equal(textFunctions.hex2dec, undefined);
});

test("every function is separate from the other lists and has plainly named arguments", () => {
  for (const name of names) {
    const { keys, text, result } = textFunctions[name]!;
    assert.equal(numericFunctions[name], undefined, name);
    assert.equal(booleanFunctions[name], undefined, name);
    assert.equal(dateFunctions[name], undefined, name);
    assert.match(name, /^[a-z][A-Za-z0-9]*$/, name);
    assert.ok(keys.length >= 1 && keys.length <= 4, name);
    assert.equal(new Set(keys.map(item => item.toLowerCase())).size, keys.length, name);
    for (const item of keys) {
      assert.match(item, /^[a-z][A-Za-z0-9]*$/, name);
      assert.ok(!["driveId", "driveItemId", "value", "error"].includes(item), name);
    }
    assert.ok(["number", "text", "boolean"].includes(result), name);
    assert.equal(new Set(text).size, text.length, name);
    assert.deepEqual(keys.filter(item => text.includes(item)), text, name);
    assert.ok(text.length > 0 || result === "text", name);
  }
});

test("the kinds of result are counted exactly", () => {
  assert.equal(count("text"), 39);
  assert.equal(count("number"), 14);
  assert.equal(count("boolean"), 1);
  assert.deepEqual(names.filter(name => !textFunctions[name]!.text.length),
    ["base", "dec2Bin", "dec2Hex", "dec2Oct", "roman"]);
});

test("functions with unbounded, regional, character set, link, list or open results stay out", () => {
  for (const name of ["rept", "substitute", "concatenate", "code", "char", "unichar", "hyperlink", "clean", "datevalue",
    "timevalue", "value", "text", "dollar", "usdollar", "fixed", "bahtText", "asc", "dbcs", "findB", "leftb", "lenb",
    "midb", "replaceB", "rightb", "imSum", "imProduct", "t", "n", "isText", "if", "vlookup"]) {
    assert.equal(textFunctions[name], undefined, name);
  }
});
