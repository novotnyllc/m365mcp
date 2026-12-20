import assert from "node:assert/strict";
import test from "node:test";
import { dayCountCalculation, calculations, booleanCalculations, dateCalculations, textCalculations } from "@m365mcp/graph/src/reads/excel.ts";
import { extraReads, evidenceReads } from "@m365mcp/graph/src/registry.ts";
import { describeChoice } from "../../apps/m365/src/consent.ts";
import { compileSelection } from "../../apps/m365/src/registration.ts";
import { releasePins } from "../../apps/m365/src/release-pins.ts";
import { pinnedRelease } from "../../apps/m365/src/release-snapshot.ts";
import { release } from "../../apps/m365/src/release-selection.ts";
import { createWorkloadDiscovery, discoveryOption } from "../../apps/m365/src/discovery.ts";
import { excelIntent } from "../../apps/m365/src/excel-intent.ts";

// Probe the held contracts without changing release selection or issuing a request.
const typed = [...booleanCalculations, ...dateCalculations, ...textCalculations];
const producers = ["files.drives.list", "files.drive.root.children.list"];
const options = [...extraReads.filter(x => producers.includes(x.right.id) ||
  ["excel.functions.sqrt", "excel.functions.round", "excel.worksheets.list"].includes(x.right.id)), ...typed];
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
    'Excel future "asset"', "Excel function ‘FIND’", "Search for “NORM.S.DIST”", "Find ＇SQRT＇", "Busca ｀LEN｀", "｢SQRT｣を検索", "Excelの「LEN」を検索", "Look up 'SQRT' in the workbook",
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

test("literal calls must match the complete reviewed scalar signature before any grant guidance", async () => {
  for (const [name, valid, ...invalid] of [
    ["not", "NOT(false)", "NOT(1)", "NOT(true,false)", 'NOT("true")'],
    ["date", "DATE(2026,10,9)", "DATE(2026,10)", "DATE(2026,true,9)"],
    ["find", 'FIND("x","x,y",1)', 'FIND("x",1,"y")', 'FIND("", "abc",1)'],
    ["len", 'LEN("TRUE")', "LEN(true)", 'LEN(" ＋1")', 'LEN("' + "x".repeat(257) + '")'],
    ["sqrt", "SQRT(16)", "SQRT(false)", "SQRT(1,2)", "SQRT(1e309)"],
  ]) {
    const op = "excel.functions." + name;
    for (const locale of ["en", "es", "ja"]) {
      const query = { task: valid, locale };
      assert.ok((await discover(query, op)).split("\n")[1]?.startsWith(op + "("), valid);
      assert.ok((await discover(query, op, "off")).split("\n")[1]?.startsWith(op + " "), valid);
      assert.equal(await discover(query, op, "hidden"), "", valid);
      for (const task of invalid) {
        assert.equal(excelIntent(task), undefined, task);
        for (const state of ["on", "off", "hidden"])
          assert.equal(await discover({ task, locale }, op, state), "", task);
      }
    }
  }
});

test("every compiled scalar example identifies its function and rejects a missing or mistyped argument", () => {
  for (const { operation: { op, example }, references } of [...calculations, ...typed]) {
    const name = op.split(".").at(-1);
    const args = Object.entries(example).filter(([key]) => !Object.hasOwn(references.consumes, key))
      .map(([, value]) => value);
    const call = values => name.toUpperCase().replaceAll("_", ".") + "(" +
      values.map(value => JSON.stringify(value)).join(",") + ")";
    assert.equal(excelIntent(call(args))?.name, name, op);
    assert.equal(excelIntent(call(args.slice(1))), undefined, op);
    for (const [index, value] of args.entries())
      assert.equal(excelIntent(call(args.with(index, typeof value === "number" ? true : 1))), undefined, op);
  }
});

test("a held date function cannot redirect a mixed request to rounding", async () => {
  const round = "excel.functions.round";
  for (const [locale, task] of [
    ["en", "Use Excel DAYS360 for this interval and round the answer"],
    ["es", "En Excel usa DAYS360 y redondea el resultado"],
    ["ja", "ExcelのDAYS360で求めた日数を四捨五入して"],
  ]) {
    assert.equal(excelIntent(task), undefined, task);
    for (const state of ["on", "off", "hidden"])
      assert.equal(await discover({ task, locale }, round, state), "", task);
  }
  assert.equal(excelIntent("Excel round the number labeled ‘DAYS360’")?.name, "round");
});

test("the held function has no evidence row, extra allocation or approved pin", () => {
  const { right } = dayCountCalculation;
  assert.equal(right.id, "excel.functions.days360");
  for (const catalog of [evidenceReads, extraReads])
    assert.ok(!catalog.some(read => read.right.id === right.id));
  assert.ok(!releasePins.reads.some(([id]) => id === right.id));
  assert.throws(() => compileSelection({ reads: [dayCountCalculation], changes: [] }), /Unreviewed registration/);
  const extra = [right.id, right.revision, right.limits, right.scopes];
  assert.throws(() => pinnedRelease({ ...releasePins, reads: [...releasePins.reads, extra] }), /Unavailable release selection/);
});

test("file-listed workbook choices use reviewed localized descriptions for each operation", () => {
  const workbook = release.rights.filter(r => r.id.startsWith("excel.drive."));
  assert.equal(workbook.length, 5);
  for (const right of workbook) {
    for (const locale of ["en", "es", "ja"]) {
      const { label, description } = describeChoice(right, locale);
      assert.equal(label, right.readChoice.label[locale]);
      assert.ok(description.startsWith(right.readChoice.impact[locale]), right.id);
      assert.match(description, /file list|lista de archivos|ファイル一覧/);
      if (right.id.endsWith(".range")) {
        assert.match(description, /formulas|fórmulas|数式/);
        assert.match(description, /2,?500/);
        assert.match(description, /untrusted|confianza|信頼できない/);
      } else if (/\.worksheets?$/.test(right.id)) assert.match(description, /visibility|visibilidad|表示状態/);
      else assert.match(description, /headers|encabezados|見出し/);
    }
  }
});

test("natural radix conversion depends on both bases in order", async () => {
  for (const [name, locale, task] of [
    ["bin2Oct", "en", "In Excel convert binary 110 to octal"],
    ["oct2Hex", "es", "Convierte el número octal 27 a hexadecimal en Excel"],
    ["dec2Bin", "ja", "Excelで10進数の27を2進数に変換して"],
  ]) {
    const op = "excel.functions." + name;
    assert.equal((await discover({ task, locale }, op)).split("\n")[1]?.split("(")[0], op);
    assert.match(await discover({ task, locale }, op, "off"), / off\n/);
    assert.equal(await discover({ task, locale }, op, "hidden"), "");
  }
  for (const task of ["Convert decimal to binary or octal in Excel", "Convierte una celda de Excel de octal a decimal", "Excelで2進数と16進数を変換"])
    assert.equal(await discover({ task }, "excel.functions.hex2Dec"), "");
});
