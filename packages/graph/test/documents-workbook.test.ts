import assert from "node:assert/strict";
import test from "node:test";
import { unzipSync } from "fflate";
import { readDocument } from "../src/documents.ts";
import { createWorkbook } from "../src/documents-workbook.ts";

test("a saved workbook contains only one literal worksheet and internal package relationships", () => {
  const rows = [["Alpha & <B>", 7], ["東京", -5], ["0012", 0]];
  const bytes = createWorkbook(rows);
  assert.deepEqual(createWorkbook(rows), bytes);
  const files = unzipSync(bytes);
  assert.deepEqual(Object.keys(files).sort(), ["[Content_Types].xml", "_rels/.rels", "xl/_rels/workbook.xml.rels",
    "xl/workbook.xml", "xl/worksheets/sheet1.xml"]);
  const xml = (part: string) => new TextDecoder().decode(files[part]);
  assert.match(xml("xl/workbook.xml"), /<sheet name="Data" sheetId="1" r:id="rId1"\/>/);
  assert.match(xml("xl/worksheets/sheet1.xml"), /<c r="A3" t="inlineStr"><is><t>0012<\/t>/);
  assert.match(xml("xl/worksheets/sheet1.xml"), /<c r="B2"><v>-5<\/v>/);
  assert.doesNotMatch(xml("xl/worksheets/sheet1.xml"), /<f\b|<hyperlink|<external/);
  for (const part of ["_rels/.rels", "xl/_rels/workbook.xml.rels"]) {
    assert.doesNotMatch(xml(part), /TargetMode|Target="(?:[a-z]+:|\/)/i);
  }
  assert.deepEqual(readDocument("xlsx", bytes), {
    format: "xlsx", truncated: false, source: "saved cell values without recalculation",
    text: '["Data","A1","Alpha & <B>"]\n["Data","B1","7"]\n["Data","A2","東京"]\n["Data","B2","-5"]\n["Data","A3","0012"]\n["Data","B3","0"]',
  });
});

test("all cells fit the saved projection and formula-like, ambiguous or oversized inputs fail", () => {
  const largest = Array.from({ length: 8 }, () => Array(6).fill('"'.repeat(64)));
  const result = readDocument("xlsx", createWorkbook(largest));
  assert.equal(result.truncated, false);
  assert.equal(result.text.split("\n").length, 48);
  for (const value of ["", " leading", "trailing ", "x\ny", "\u202e", "x\0", "=1+1", "@SUM", "-2", "+3", "_x003D_",
    "a".repeat(65), null, [], false, { formula: "A1" }, 1.5, NaN, Infinity, 1_000_000_000]) {
    assert.throws(() => createWorkbook([[value]]), { code: "invalid_arguments" });
  }
  for (const value of [[], [[]], Array(9).fill([1]), [Array(7).fill(1)]]) {
    assert.throws(() => createWorkbook(value), { code: "invalid_arguments" });
  }
});
