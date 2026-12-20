import assert from "node:assert/strict";
import test from "node:test";
import { classify, review, type Source } from "../families.ts";
import { area, resolutions } from "./excel.ts";

const drives = "/drives/{drive-id}/items/{driveItem-id}/workbook";
const own = "/me/drive/items/{}/workbook";
const byPath = "/me/drive/root:/{}:/workbook";

function operation(method: string, tail: string, version = "v1.0"): Source {
  return {
    kind: "operation", id: version + ":" + method + " " + tail, version, topic: "Excel", subgroup: "workbook", method,
    path: drives + tail, operationId: "drives.items.workbook", documentation: [], scopes: [], body: method !== "GET",
    parameters: [], grouped: [], selector: "drives", unusual: false,
  };
}

function reference(method: string, path: string | null, version = "v1.0"): Source {
  const request = method + " " + path;
  return {
    kind: "documentation", id: version + ":api/page.md#" + request, version, topic: "Excel", subgroup: "workbook", method, path,
    request, documentation: "page", scopes: ["Files.ReadWrite"],
  };
}

function decide(row: Source) {
  const family = classify(area, row);
  assert(family, "unclassified " + row.id);
  return family;
}

test("drive and item addressing stay apart", () => {
  const rows = [
    operation("GET", "/worksheets"), reference("GET", own + "/worksheets"), reference("GET", byPath + "/worksheets"),
    reference("GET", "/users/{}/drive/items/{}/workbook/worksheets"), reference("GET", "/users/{}/drive/root:/{}:/workbook/worksheets"),
  ];
  assert.deepEqual(rows.map(row => decide(row)), [
    "drive by ID, item by ID", "own drive, item by ID", "own drive, item by path",
    "drive of user by ID, item by ID", "drive of user by ID, item by path",
  ].map(location => ({ task: "list worksheets", target: location + ": workbook", effect: "read" })));
  const unqualified = decide(reference("GET", "/drive/items/{}/workbook/worksheets"));
  assert.equal(unqualified.status, "review");
  assert.equal(unqualified.target, "unqualified drive, item by ID: workbook");
});

test("containers, selectors and range parameters stay apart", () => {
  const tails = [
    "/tables/{workbookTable-id}", "/tables/itemAt(index={index})", "/worksheets/{workbookWorksheet-id}/tables/{workbookTable-id}",
    "/worksheets/{workbookWorksheet-id}/range()", "/worksheets/{workbookWorksheet-id}/range(address='{address}')",
    "/worksheets/{workbookWorksheet-id}/usedRange()", "/worksheets/{workbookWorksheet-id}/usedRange(valuesOnly={valuesOnly})",
    "/worksheets/{workbookWorksheet-id}/cell(row={row},column={column})", "/names/{workbookNamedItem-id}/range()",
    "/worksheets/{workbookWorksheet-id}/range()/columnsAfter()", "/worksheets/{workbookWorksheet-id}/range()/columnsAfter(count={count})",
    "/tables/$count", "/tables/count()",
  ];
  const families = tails.map(tail => decide(operation("GET", tail)));
  assert(families.every(family => family.effect === "read" && family.status === undefined));
  assert.equal(new Set(families.map(family => family.task + " | " + family.target)).size, tails.length);
  assert.deepEqual(families[4], {
    task: "get range by address", target: "drive by ID, item by ID: workbook > worksheet", effect: "read",
  });
});

test("sessions, calculation and range writes carry their own effects", () => {
  const range = "/worksheets/{workbookWorksheet-id}/range()";
  const effects = [
    "/createSession", "/refreshSession", "/closeSession", "/application/calculate", "/functions/abs", "/functions/bitand",
    range + "/clear", range + "/delete", range + "/insert", "/tables/{workbookTable-id}/sort/apply",
    "/worksheets/{workbookWorksheet-id}/protection/protect", "/tables/add", "/comments/{workbookComment-id}/replies",
  ].map(tail => decide(operation("POST", tail)).effect);
  assert.deepEqual(effects, [
    "create session", "refresh session", "close session", "recalculate", "calculate", "calculate",
    "clear", "delete", "insert", "reorder", "protect", "create", "post",
  ]);
  assert.notEqual(decide(operation("POST", "/functions/abs")).task, decide(operation("POST", "/functions/bitand")).task);
});

test("version gaps and reference mismatches go to review", () => {
  const stable = decide(operation("POST", "/comments"));
  assert.equal(stable.status, "review");
  assert.match(stable.reason ?? "", /stable reference has no matching page/);
  assert.deepEqual(decide(operation("POST", "/comments", "beta")), {
    task: "create comment", target: "drive by ID, item by ID: workbook", effect: "post",
  });
  const flagged: readonly [Source, RegExp][] = [
    [operation("GET", "/worksheets/{workbookWorksheet-id}/tasks", "beta"), /only in beta/],
    [operation("DELETE", ""), /generated write/],
    [operation("POST", "/worksheets/{workbookWorksheet-id}/pivotTables"), /generated write/],
    [reference("GET", own + "/worksheets/{}/range"), /spells a segment differently/],
    [reference("GET", own + "/worksheets/{}/Range(address='<address>')"), /spells a segment differently/],
    [reference("POST", own + "/worksheets/{}/range/row"), /uses POST/],
    [reference("PATCH", own + "/names/{}/range"), /range update/],
    [reference("GET", own + "/worksheets/{}/range(address={})/visibleView/itemAt(index={})"), /only in reference requests/],
    [reference("POST", own + "/worksheets/{}/charts/"), /malformed/],
  ];
  for (const [row, reason] of flagged) {
    const family = decide(row);
    assert.equal(family.status, "review", row.id);
    assert.match(family.reason ?? "", reason, row.id);
  }
  assert.equal(decide(reference("GET", own + "/worksheets/{}/range(address='<address>')")).status, undefined);
});

test("unknown segments, methods and prefixes stay unclassified", () => {
  const unknown = [
    operation("GET", "/worksheets/{workbookWorksheet-id}/unknown"), operation("GET", "/unknown"),
    operation("PUT", "/worksheets"), operation("DELETE", "/worksheets"), operation("GET", "/functions/abs"),
    operation("POST", "/functions/abs/extra"), operation("GET", "/worksheets/{workbookWorksheet-id}/range"),
    operation("PATCH", "/worksheets/{workbookWorksheet-id}/range()"), operation("GET", "/createSession"),
    operation("POST", "/worksheets/{workbookWorksheet-id}/range()/clear/extra"),
    operation("GET", "/worksheets/{workbookWorksheet-id}/range(address='{address}',extra={extra})"),
    operation("GET", "/worksheets/{workbookWorksheet-id}/range()/itemAt(index={index})"),
    reference("GET", "/me/drive/items/{}/workbookx/worksheets"), reference("GET", "/sites/{}/drive/items/{}/workbook/worksheets"),
    reference("GET", null), reference("POST", own + "/functions/abs"), reference("GET", own + "/worksheets/{}/charts/extra/"),
  ];
  for (const row of unknown) assert.equal(classify(area, row), undefined, row.id);
  assert.throws(() => review(area, [operation("GET", "/unknown")]), /unclassified/);
  assert.equal(classify(area, { ...operation("GET", "/worksheets"), topic: "Files" }), undefined);
});

test("no source is resolved while no Excel read is registered", () => {
  assert.equal(resolutions.length, 0);
  assert.equal(Object.isFrozen(resolutions), true);
});
