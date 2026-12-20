import assert from "node:assert/strict";
import test from "node:test";
import { booleanCalculations, dateCalculations, textCalculations } from "@m365mcp/graph/src/reads/excel.ts";
import { extraReads } from "@m365mcp/graph/src/registry.ts";
import { createWorkloadDiscovery, discoveryOption } from "../../apps/m365/src/discovery.ts";
import { excelIntent } from "../../apps/m365/src/excel-intent.ts";

// Probe the held contracts without changing release selection or issuing a request.
const typed = [...booleanCalculations, ...dateCalculations, ...textCalculations];
const producers = ["files.drives.list", "files.drive.root.children.list"];
const options = [...extraReads.filter(x => producers.includes(x.right.id) ||
  ["excel.functions.sqrt", "excel.worksheets.list"].includes(x.right.id)), ...typed];
const catalog = createWorkloadDiscovery(options.map(discoveryOption));

async function discover(query, target, state = "on") {
  const rights = options.map(x => x.right);
  const grant = {
    rev: "test", rights: rights.filter(r => state === "on" || r.id !== target),
    eligible: rights.filter(r => state !== "hidden" || r.id !== target)
      .map(r => ({ ...r, status: r.id === target ? state : "on" })),
    recheck() {}, dispatch() { assert.fail("No dispatch in discovery"); },
  };
  return catalog.discover(grant, query, {}).catch(e => {
    assert.equal(e.code, "unavailable");
    return "";
  });
}

test("typed function identifiers and picker labels preserve grant and source restrictions", async () => {
  assert.deepEqual([booleanCalculations.length, dateCalculations.length, textCalculations.length], [18, 43, 54]);
  for (const { operation: { op, label } } of typed) {
    const name = op.split(".").at(-1);
    const formula = name.toUpperCase().replaceAll("_", ".");
    assert.equal(excelIntent(op)?.name, name, op);
    for (const [locale, explicit] of [
      ["en", "Excel function " + formula],
      ["es", "Función de Excel " + formula],
      ["ja", "Excelの" + formula + "関数"],
    ]) {
      assert.equal(excelIntent(explicit)?.name, name, explicit);
      for (const task of [op, label[locale], explicit]) {
        const on = await discover({ task, locale }, op);
        assert.equal(on.split("\n")[1]?.split("(")[0], op, task);
        const off = await discover({ task, locale }, op, "off");
        assert.equal(off.split("\n")[1], op + " " + label[locale] + " off", task);
        assert.doesNotMatch(off, / -> |example |args /);
        assert.doesNotMatch(await discover({ task, locale }, op, "hidden"), /excel\.| off\n/, task);
      }
    }
  }
});

test("common words, quoted data, ranges and unresolved operators never choose a calculator", async () => {
  for (const task of [
    "Find my Excel workbook", "What time was the file received?", "Find the DATE in this Excel workbook",
    "Who left the call?", "Do not replace the worksheet", "Did the stock PRICE change?",
    "¿Qué hora es?", "Busca la fecha de mi archivo Excel", "表の右にある日付と時刻を確認",
    'Excel future "asset"', "Excel function ‘FIND’", "Search for “NORM.S.DIST”", "Excelの「LEN」を検索", "Look up 'SQRT' in the workbook",
    "Search Excel for \"FIND(text)\"", "The text is «excel.functions.not»", "「DATE」",
    "Excel function DAYS360", "Excel function LEFT or RIGHT", "YEAR(A1)", "LOWER(UPPER(42))",
    "NOT(status)", "NOT(true) and REPLACE(1)", "YEAR(namedRange)", "RIGHT(sheet!B3)",
    "Excel function UNKNOWN.DATE", "ExcelのDATE関数とTIME関数",
  ]) {
    assert.equal(excelIntent(task), undefined, task);
    assert.doesNotMatch(await discover({ task }), /excel\.functions\./, task);
  }
});

test("quoted arguments never identify a second function and missing file issuers cannot be replaced", async () => {
  for (const [task, name] of [
    ["NOT(true)", "not"], ["=DATE(2025,6,1)", "date"],
    ['LEN("DATE")', "len"], ['EXACT("NOT","NOT")', "exact"],
    ['ExcelのFIND関数で「SQRT」を探す', "find"], ["NORM.S.DIST(0,TRUE)", "norm_S_Dist"],
  ]) {
    const op = "excel.functions." + name;
    assert.equal(excelIntent(task)?.name, name);
    assert.equal((await discover({ task }, op)).split("\n")[1]?.split("(")[0], op, task);
    assert.doesNotMatch(await discover({ task }, producers[1], "hidden"), /excel\.functions\./, task);
  }
});

test("calculator details disclose host, inputs and date systems within the frame", async () => {
  for (const { operation: { op, topic } } of typed) {
    for (const locale of ["en", "es", "ja"]) {
      const detail = await discover({ op, locale }, op);
      assert.match(detail, /Files.ReadWrite/);
      assert.match(detail, /files\.drive\.root\.children\.list/);
      assert.doesNotMatch(detail, /files\.drive\.(?:root\.byName|item\.children)/);
      if (topic === "excel.functions.dates") assert.match(detail, /1900.*1904/);
      if (topic === "excel.functions.text") assert.match(detail, /256.*= \+ - @/);
      assert.ok(Buffer.byteLength(JSON.stringify(detail)) <= 11632);
    }
  }
});
