import assert from "node:assert/strict";
import test from "node:test";
import { classify, documentationSource, review, type Source } from "../families.ts";
import { resolveSources, trustedChanges, trustedReads, type Resolution } from "../resolution.ts";
import { changes } from "../../../packages/graph/src/changes/excel.ts";
import { booleanFunctions } from "../../../packages/graph/src/boolean-functions.ts";
import { dateFunctions } from "../../../packages/graph/src/date-functions.ts";
import { booleanCalculations, dateCalculations, dayCountCalculation, reads, textCalculations } from "../../../packages/graph/src/reads/excel.ts";
import { driveRootGet, reads as listedFileReads, rootByName } from "../../../packages/graph/src/reads/files.ts";
import { numericFunctions } from "../../../packages/graph/src/numeric-functions.ts";
import { evidenceReads, extraChanges } from "../../../packages/graph/src/registry.ts";
import { textFunctions } from "../../../packages/graph/src/text-functions.ts";
import { area, changeProofs, resolutions, typedProof, typedProofs } from "./excel.ts";
import { area as fileArea, resolutions as fileProofs } from "./files.ts";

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

function page(version: string, slug: string, request: string, scopes = ["Files.ReadWrite"], topic = "Excel"): Source {
  return documentationSource(version, slug, scopes, { topic, subgroup: "workbook", request });
}

function drive(operationId: string, path: string, slug: string): Source {
  return {
    kind: "operation", id: "v1.0:" + operationId, version: "v1.0", topic: "Files", subgroup: "drives", method: "GET", path,
    operationId, documentation: [slug], scopes: ["Files.Read", "Files.ReadWrite"], body: false, parameters: [], grouped: [],
    selector: path.startsWith("/me") ? "me" : "drives", unusual: false,
  };
}

const lists = { worksheets: "GET " + own + "/worksheets", tables: "GET " + own + "/tables", names: "GET " + own + "/names" };
const sheetPath = own + "/worksheets/{}";
const cellsPath = sheetPath + "/range(address='<address>')";
const tablePath = own + "/tables/{}";
// Each registered worksheet, table or range read with its v1.0 page, its route, whether the beta page of the same name
// repeats the request, and a second v1.0 page that documents the same request.
const selected: readonly (readonly [suffix: string, slug: string, path: string, beta: boolean, twin?: string])[] = [
  ["worksheet.get", "worksheet-get", sheetPath, true],
  ["worksheet.tables.list", "worksheet-list-tables", sheetPath + "/tables", true, "table-list"],
  ["worksheet.charts.list", "worksheet-list-charts", sheetPath + "/charts", true, "chart-list"],
  ["worksheet.pivotTables.list", "workbookworksheet-list-pivottables", sheetPath + "/pivotTables", true],
  ["worksheet.protection.get", "worksheetprotection-get", sheetPath + "/protection", true],
  ["worksheet.usedRange.get", "worksheet-usedrange", sheetPath + "/usedRange", false],
  ["worksheet.range.get", "range-get", cellsPath, true],
  ["range.format.get", "rangeformat-get", cellsPath + "/format", true],
  ["range.font.get", "rangefont-get", cellsPath + "/format/font", true],
  ["range.fill.get", "rangefill-get", cellsPath + "/format/fill", true],
  ["range.borders.list", "rangeborder-list", cellsPath + "/format/borders", true, "rangeformat-list-borders"],
  ["table.get", "table-get", tablePath, true],
  ["table.columns.list", "table-list-columns", tablePath + "/columns", true, "tablecolumn-list"],
  ["table.rows.list", "table-list-rows", tablePath + "/rows", true, "tablerow-list"],
  ["table.range.get", "table-range", tablePath + "/range", true],
  ["table.headerRowRange.get", "table-headerrowrange", tablePath + "/headerRowRange", false],
  ["table.dataBodyRange.get", "table-databodyrange", tablePath + "/dataBodyRange", false],
  ["table.totalRowRange.get", "table-totalrowrange", tablePath + "/totalRowRange", false],
  ["table.sort.get", "tablesort-get", tablePath + "/sort", true],
];
const unselected = new Set(["worksheet.usedRange.get", "table.range.get", "table.headerRowRange.get", "table.dataBodyRange.get",
  "table.totalRowRange.get"]);
const selectionRows = selected.flatMap(([, slug, path, beta, twin]) => [
  page("v1.0", slug, "GET " + path), ...(beta ? [page("beta", slug, "GET " + path)] : []),
  ...(twin ? [page("v1.0", twin, "GET " + path)] : []),
]);
// The beta second pages repeat the request, and the beta used range page spells its last segment differently. The
// /drives operation row has no scope evidence. None of them has a proof.
const driveRange = operation("GET", "/worksheets/{workbookWorksheet-id}/range(address='{address}')");
const heldSelections = [
  ...selected.flatMap(([, , path, , twin]) => (twin ? [page("beta", twin, "GET " + path)] : [])),
  page("beta", "worksheet-usedrange", "GET " + sheetPath + "/UsedRange"), driveRange,
];
// The exact root filename lookup and the root read it depends on feed the worksheet list alone.
const fileReads = [...listedFileReads, driveRootGet, rootByName];
const namedRows = [
  page("v1.0", "driveitem-get", "GET /me/drive/root", ["Files.Read", "Files.ReadWrite"], "Files"),
  page("v1.0", "driveitem-get", "GET /drives/{}/root:/{}", ["Files.Read", "Files.ReadWrite"], "Files"),
];
const helperRows = [
  page("v1.0", "driveitem-get", "GET /me/drive/items/{}", ["Files.Read", "Files.ReadWrite"], "Files"),
  page("v1.0", "workbook-createsession", "POST " + own + "/createSession"),
  page("v1.0", "workbook-closesession", "POST " + own + "/closeSession"),
];
const unproven = [
  page("v1.0", "workbook-list-tables", lists.tables, ["Files.Read"]), page("beta", "workbook-list-tables", lists.tables),
  page("beta", "worksheet-list", lists.worksheets), operation("GET", "/worksheets"), ...heldSelections,
];
const rootChildren = "GET /drives/{}/root/children";
const functionNames = Object.keys(numericFunctions);
const functionRows = functionNames.map(name => functionPage(name));
// The pinned inventory lists each function as an operation addressed through /drives. Those rows carry no scope evidence.
const driveFunctions = functionNames.map(name => operation("POST", "/functions/" + name));
const sources = [
  page("v1.0", "workbook-list-worksheets", lists.worksheets), page("beta", "workbook-list-worksheets", lists.worksheets),
  page("v1.0", "worksheet-list", lists.worksheets), page("v1.0", "table-list", lists.tables), page("beta", "table-list", lists.tables),
  page("v1.0", "workbook-list-names", lists.names), page("beta", "workbook-list-names", lists.names),
  page("v1.0", "nameditem-list", lists.names), ...helperRows, ...namedRows, ...unproven, ...functionRows, ...driveFunctions, ...selectionRows,
  drive("me.ListDrives", "/me/drives", "drive-list"),
  drive("drives.GetItems", "/drives/{drive-id}/items/{driveItem-id}", "driveitem-get"),
  drive("drives.items.ListChildren", "/drives/{drive-id}/items/{driveItem-id}/children", "driveitem-list-children"),
  drive("drives.items.ListVersions", "/drives/{drive-id}/items/{driveItem-id}/versions", "driveitem-list-versions"),
  ...["v1.0", "beta"].map(version => ({
    ...page(version, "driveitem-list-children", rootChildren, ["Files.Read"], "Files"), id: version + ":resources/onedrive.md#" + rootChildren,
  })),
];
// A function row is keyed by its own source ID because the workbook resource page is not an API page.
const pages = new Map<string, readonly string[]>(sources.map(row => [
  functionRows.includes(row) ? row.id : row.version + ":api/" + [row.documentation].flat()[0] + ".md",
  row.topic === "Files" ? ["Files.Read", "Files.ReadWrite"] : row.scopes,
]));
// Only the file reads and proofs whose source rows the fixture carries are loaded.
const carried = new Set(sources.map(row => row.id));
const driveReads = fileReads.filter(({ transport }) => carried.has(transport.version + ":" + transport.operationId) || carried.has(transport.operationId));
// The shared root and item routes also have Teams, group and site variants.
// Only the home-drive primaries can issue workbook inputs.
const driveProofs = fileProofs.filter(proof => carried.has(proof.sourceId) && proof.kind !== "excluded" &&
  driveReads.some(read => read.transport.id === proof.transportId)).map(proof =>
  (proof.kind === "omission" || proof.kind === "selected") && ["files.drive.root.children.list", "files.drive.item.get",
    "files.drive.item.children.list"].includes(proof.transportId) ? { ...proof, siblings: undefined } : proof);
const excelReads = trustedReads(reads);
const registered = trustedReads([...driveReads, ...reads]);
const compared = ["method", "scope", "target", "effect", "authority", "projection", "paging", "preconditions"] as const;
// Registered change proofs follow the read proofs, so read fixtures take the reads alone.
const readProofs = resolutions.slice(0, 163);
const listProofs = readProofs.slice(0, 8);
const functionProofs = readProofs.slice(8, 124);
const selectionProofs = readProofs.slice(124, 163);

// One group per row keeps every row under its own classified family without needing a row for every rule.
function resolve(proofs: readonly Resolution[], transports: Parameters<typeof resolveSources>[2] = registered,
  rows: readonly Source[] = sources, scopes = pages) {
  const groups = rows.map(source => {
    const family = classify(source.topic === "Files" ? fileArea : area, source);
    assert(family && family.status !== "excluded", "unclassified " + source.id);
    const { task, target, effect } = family;
    return { topic: source.topic, task, target, effect, status: "review" as const,
      members: [{ source, rule: "fixture", reason: family.reason, evidence: undefined }] };
  });
  return resolveSources(groups, scopes, transports, new Map([["Excel", proofs], ["Files", driveProofs]]));
}

function replace(index: number, change: Partial<Resolution>) {
  return readProofs.map((proof, at) => (at === index ? { ...proof, ...change } as Resolution : proof));
}

test("Excel proofs require registered workbook reads", () => {
  assert.deepEqual(driveReads.map(read => read.transport.id), ["files.drives.list", "files.drive.root.children.list", "files.drive.item.get",
    "files.drive.item.children.list", "files.drive.item.versions.list", "files.drive.root.get", "files.drive.root.byName.get"]);
  assert.equal(driveProofs.length, 8);
  assert.throws(() => resolve(readProofs, trustedReads(driveReads)), /unregistered transport/);
  assert.equal(resolve([], trustedReads(driveReads)).filter(d => d.kind !== "pending" && !d.transportId?.startsWith("files.")).length, 0);
});

test("list proofs name only the eight list pages that carry their own Files.ReadWrite evidence", () => {
  assert.equal(Object.isFrozen(resolutions), true);
  assert.equal(readProofs.length, 163);
  assert.deepEqual(listProofs.map(proof => [proof.kind, proof.sourceId]), [
    ["omission", "v1.0:api/workbook-list-worksheets.md#" + lists.worksheets],
    ["alternate", "beta:api/workbook-list-worksheets.md#" + lists.worksheets],
    ["twin", "v1.0:api/worksheet-list.md#" + lists.worksheets],
    ["omission", "v1.0:api/table-list.md#" + lists.tables],
    ["alternate", "beta:api/table-list.md#" + lists.tables],
    ["omission", "v1.0:api/workbook-list-names.md#" + lists.names],
    ["alternate", "beta:api/workbook-list-names.md#" + lists.names],
    ["twin", "v1.0:api/nameditem-list.md#" + lists.names],
  ]);
  for (const proof of listProofs) {
    assert(proof.kind !== "excluded");
    assert.deepEqual([proof.scope, proof.method, proof.target, proof.effect, proof.paging],
      ["Files.ReadWrite", "GET", "me", "read", "page"], proof.sourceId);
    assert.equal(proof.sourceId, proof.version + ":api/" + proof.documentation + ".md#GET " + proof.path);
    assert.match(proof.path, /^\/me\/drive\/items\/\{\}\/workbook\/(worksheets|tables|names)$/);
    assert.doesNotMatch(proof.preconditions, /"persistChanges":true|Files\.Read"|\/drives\/|root:/);
  }
  const boundary = listProofs.filter(proof => /work or school accounts only/.test(proof.reason));
  assert.deepEqual(boundary.map(proof => proof.sourceId), ["beta:api/table-list.md#" + lists.tables]);
  assert.match(boundary[0]?.reason ?? "", /personal accounts, which the v1\.0 page does not support and the read never serves/);
  assert.match(boundary[0]?.reason ?? "", /single request with the same projection and no continuation/);
  assert.match(boundary[0]?.reason ?? "", /no explicit \$top detail, so multi-page equivalence and a direct beta operation are not proven/);
  assert.match(boundary[0]?.reason ?? "", /nothing was verified live/);
});

test("each registered proof equals the compiled read it names", () => {
  assert.deepEqual(excelReads.map(read => read.id), ["excel.worksheets.list", "excel.tables.list", "excel.names.list",
    ...selected.map(([suffix]) => "excel." + suffix), ...functionNames.map(name => "excel.functions." + name)]);
  assert.equal(new Set(readProofs.map(proof => proof.sourceId)).size, 163);
  for (const read of excelReads) {
    const proofs = readProofs.filter(proof => proof.kind !== "excluded" && proof.transportId === read.id);
    const [primary] = proofs;
    assert(primary && primary.kind === "omission" && primary.sourceId === read.operationId, read.id);
    assert.deepEqual([primary.version, primary.documentation, primary.path], [read.version, read.documentation,
      read.path.replace("{driveItem-id}", "{}").replace("{id|name}", "{}").replace("{address}", "<address>")]);
    for (const proof of proofs) {
      assert(proof.kind !== "excluded");
      for (const key of compared) assert.equal(proof[key], read[key], proof.sourceId + " " + key);
    }
    const steps = JSON.parse(read.preconditions).workbookHelpers;
    assert.deepEqual(steps.map((step: { operationId: string }) => step.operationId), helperRows.map(row => row.id));
    assert.deepEqual(steps.map((step: { body: unknown }) => step.body), [null, { persistChanges: false }, null]);
  }
});

test("the paired proof binds each read to its page, its three private steps and the registered file producers", () => {
  const decisions = new Map(resolve(readProofs).map(decision => [decision.sourceId, decision]));
  for (const proof of readProofs) {
    const decision = decisions.get(proof.sourceId);
    assert(proof.kind !== "excluded" && decision);
    assert.deepEqual([decision.kind, decision.transportId, decision.evidence], [proof.kind, proof.transportId, proof.documentation]);
    assert.deepEqual(decision.preflights, proof.kind === "omission" ? helperRows.map(row => row.id) : undefined);
  }
  for (const row of [...helperRows, ...unproven]) assert.equal(decisions.get(row.id)?.kind, "pending", row.id);
  const [sheet, , , table] = listProofs;
  assert(sheet && table && sheet.kind !== "excluded" && table.kind !== "excluded");
  assert.throws(() => resolve([]), /lacks primary proof/);
  assert.throws(() => resolve(readProofs.filter(proof => proof.kind !== "omission")), /lacks primary proof/);
  assert.throws(() => resolve(replace(0, { scope: "Files.Read" })), /missing delegated scope/);
  for (const [found, changed] of [["\"persistChanges\":false", "\"persistChanges\":true"], ["files.drives.list", "files.other"]] as const) {
    assert.throws(() => resolve(replace(0, { preconditions: sheet.preconditions.replace(found, changed) })), /mismatched preconditions/);
  }
  assert.throws(() => resolve(replace(0, { paging: "single" })), /mismatched paging/);
  assert.throws(() => resolve(replace(3, { projection: sheet.projection })), /mismatched projection/);
  assert.throws(() => resolve([...readProofs, { ...table, kind: "twin", documentation: "workbook-list-tables",
    sourceId: "v1.0:api/workbook-list-tables.md#" + lists.tables }]), /missing delegated scope/);
  for (const [kind, rejection] of [["twin", /invalid documentation twin/], ["alternate", /invalid alternate/]] as const) {
    assert.throws(() => resolve([...readProofs, { ...table, kind, version: "beta", documentation: "workbook-list-tables",
      sourceId: "beta:api/workbook-list-tables.md#" + lists.tables }]), rejection);
  }
  assert.throws(() => resolve([...readProofs, { ...sheet, kind: "alternate", version: "beta", documentation: "worksheet-list",
    sourceId: "beta:api/worksheet-list.md#" + lists.worksheets }]), /invalid alternate/);
  assert.throws(() => resolve([...readProofs, { ...sheet, kind: "alias", target: "drives", path: drives + "/worksheets",
    sourceId: "v1.0:GET /worksheets" }]), /unrelated documentation/);
  for (const missing of helperRows) {
    assert.throws(() => resolve(readProofs, registered, sources.filter(row => row !== missing)), /unverified workbook helper/);
  }
  for (const producer of ["files.drives.list", "files.drive.root.children.list", "files.drive.item.children.list"]) {
    assert.throws(() => resolve(readProofs, registered.filter(read => read.id !== producer)), /missing workbook producer/);
  }
});

test("only the worksheet list proofs accept the exact root filename lookup", () => {
  const named = "files.drive.root.byName.get";
  const listed = ["files.drive.root.children.list", "files.drive.item.children.list"];
  for (const proof of readProofs) {
    assert(proof.kind !== "excluded");
    const sheets = proof.transportId === "excel.worksheets.list";
    assert.deepEqual(JSON.parse(proof.preconditions).consumes.driveItemId.from, sheets ? [...listed, named] : listed, proof.sourceId);
    assert.equal(proof.preconditions.includes(named), sheets, proof.sourceId);
    assert.equal(proof.reason.includes("one exact filename in the root"), sheets, proof.sourceId);
  }
  assert.equal(readProofs.filter(proof => proof.kind !== "excluded" && proof.preconditions.includes(named)).length, 3);
  for (const proof of changeProofs) assert.equal(JSON.stringify(proof.kind !== "excluded" && proof.reason).includes(named), false);
  // The lookup and the root read behind it must both be registered Files reads with their own proofs.
  for (const producer of ["files.drive.root.get", named]) {
    assert.throws(() => resolve(readProofs, registered.filter(read => read.id !== producer)), /missing workbook producer/);
  }
  const [sheet, , , table] = listProofs;
  assert(sheet && table && sheet.kind !== "excluded" && table.kind !== "excluded");
  const widen = (text: string) => text.replace("\"files.drive.item.children.list\"]", "\"files.drive.item.children.list\",\"" + named + "\"]");
  assert.notEqual(widen(table.preconditions), table.preconditions);
  assert.throws(() => resolve(replace(3, { preconditions: widen(table.preconditions) })), /mismatched preconditions/);
  assert.throws(() => resolve(replace(0, { preconditions: sheet.preconditions.replace(",\"" + named + "\"", "") })),
    /mismatched preconditions/);
  // A registry whose table list claimed the lookup is refused even when its proof claims the same.
  const claimed = registered.map(read => (read.id === "excel.tables.list" ? { ...read, preconditions: widen(read.preconditions) } : read));
  assert.throws(() => resolve(readProofs.map(proof => (proof.kind !== "excluded" && proof.transportId === "excel.tables.list"
    ? { ...proof, preconditions: widen(proof.preconditions) } : proof)), claimed), /unexpected exact-name consumer|untrusted/);
});

function functionPage(name: string, change: Partial<{ id: string; version: string; documentation: string; path: string; method: string }> = {}): Source {
  const method = change.method ?? "POST";
  const path = change.path ?? own + "/functions/" + name;
  const request = method + " " + path;
  return {
    kind: "documentation", id: change.id ?? "v1.0:resources/workbook.md#" + request, version: change.version ?? "v1.0", topic: "Excel",
    subgroup: "functions", method, path, request, documentation: change.documentation ?? "workbook", scopes: ["Files.ReadWrite"],
  };
}

test("the workbook resource page covers each listed numeric function on the own drive by item ID only", () => {
  const names = Object.keys(numericFunctions);
  assert.equal(names.length, 116);
  for (const name of names) {
    assert.deepEqual(classify(area, functionPage(name)), {
      task: "evaluate worksheet function " + name, target: "own drive, item by ID: workbook > functions", effect: "calculate",
    });
  }
  assert.equal(new Set(names.map(name => decide(functionPage(name)).task)).size, 116);
  assert.notEqual(decide(functionPage("pmt")).target, decide(operation("POST", "/functions/pmt")).target);
  const refused = [
    functionPage("vlookup"), functionPage("sum"), functionPage("now"), functionPage("today"), functionPage("rept"),
    functionPage("substitute"), functionPage("hyperlink"), functionPage("pi"), functionPage("PMT"), functionPage("ISEVEN"),
    functionPage("beta_inv"), functionPage("constructor"), functionPage("toString"), functionPage("{function-name}"),
    functionPage("pmt", { version: "beta" }), functionPage("pmt", { documentation: "workbook-createsession" }),
    functionPage("pmt", { documentation: "excel" }), functionPage("pmt", { method: "GET" }),
    functionPage("pmt", { id: "beta:resources/workbook.md#POST " + own + "/functions/pmt" }),
    functionPage("pmt", { id: "v1.0:resources/excel.md#POST " + own + "/functions/pmt" }),
    functionPage("pmt", { id: "v1.0:resources/workbook.md#POST " + own + "/functions/abs" }),
    functionPage("pmt", { path: byPath + "/functions/pmt" }), functionPage("pmt", { path: drives + "/functions/pmt" }),
    functionPage("pmt", { path: "/me/drive/root/workbook/functions/pmt" }),
    functionPage("pmt", { path: "/users/{}/drive/items/{}/workbook/functions/pmt" }),
    functionPage("pmt", { path: own + "/functions/pmt/extra" }),
    functionPage("pmt", { path: own + "/functions/abs", id: "v1.0:resources/workbook.md#POST " + own + "/functions/pmt" }),
  ];
  for (const row of refused) assert.equal(classify(area, row), undefined, row.id + " " + row.path);
});

const typedNames = [...Object.keys(booleanFunctions), ...Object.keys(dateFunctions), ...Object.keys(textFunctions)];
const typedCalculators = [...booleanCalculations, ...dateCalculations, ...textCalculations];
const typedRows = typedProofs.map(proof => functionPage(proof.kind === "excluded" ? "" : proof.transportId.slice("excel.functions.".length)));
const typedSources = [...sources, ...typedRows];
const typedPages = new Map([...pages, ...typedRows.map(row => [row.id, row.scopes] as const)]);
const typedRegistered = trustedReads([...driveReads, ...reads, ...typedCalculators]);
function typed(name: string) {
  const proof = typedProofs.find(entry => entry.kind !== "excluded" && entry.transportId === "excel.functions." + name);
  assert(proof && proof.kind === "omission", name);
  return { proof, bound: JSON.parse(proof.preconditions) as { args: Record<string, string>; body: Record<string, string> } };
}
function resolveTyped(change: (proof: Resolution) => Resolution = proof => proof, transports = typedRegistered, scopes = typedPages) {
  return resolve([...readProofs, ...typedProofs.map(change)], transports, typedSources, scopes);
}

test("the three typed tables classify by exact name while only carried calculators get a proof", () => {
  assert.deepEqual([Object.keys(booleanFunctions).length, Object.keys(dateFunctions).length, Object.keys(textFunctions).length], [18, 44, 54]);
  assert.equal(new Set([...functionNames, ...typedNames]).size, 116 + 116);
  for (const name of typedNames) {
    assert.deepEqual(classify(area, functionPage(name)), {
      task: "evaluate worksheet function " + name, target: "own drive, item by ID: workbook > functions", effect: "calculate",
    });
    assert.equal(classify(area, functionPage(name, { version: "beta" })), undefined, name);
    assert.equal(classify(area, functionPage(name, { path: byPath + "/functions/" + name })), undefined, name);
    assert.equal(classify(area, functionPage(name, { path: drives + "/functions/" + name })), undefined, name);
  }
  assert(Object.isFrozen(typedProofs));
  const carried = evidenceReads.map(read => read.operation.op).filter(op => typedNames.some(name => op === "excel.functions." + name));
  assert.deepEqual(typedProofs.map(proof => proof.kind !== "excluded" && proof.transportId).toSorted(), carried.toSorted());
  assert.deepEqual(typedProofs.map(proof => proof.kind !== "excluded" && proof.transportId),
    typedNames.filter(name => carried.includes("excel.functions." + name)).map(name => "excel.functions." + name));
  assert.deepEqual(typedCalculators.map(read => read.operation.op), typedNames.filter(name => name !== "days360").map(name => "excel.functions." + name));
  // The day count function is listed and classified, and stays pending until its own calculator is carried.
  assert.equal(typedProofs.some(proof => proof.kind !== "excluded" && proof.transportId === "excel.functions.days360"),
    carried.includes("excel.functions.days360"));
  assert.deepEqual(resolutions.slice(163, 163 + typedProofs.length), typedProofs);
});

test("each typed calculator proof restates its typed arguments and result and matches its calculator", () => {
  assert.equal(typedProofs.length, 115);
  for (const proof of typedProofs) {
    assert(proof.kind === "omission");
    const name = proof.transportId.slice("excel.functions.".length);
    const keys = booleanFunctions[name] ?? dateFunctions[name] ?? textFunctions[name]?.keys;
    assert(keys, name);
    assert.deepEqual([proof.sourceId, proof.authority, proof.path],
      ["v1.0:resources/workbook.md#POST " + own + "/functions/" + name, proof.transportId, own + "/functions/" + name]);
    assert.deepEqual([proof.version, proof.method, proof.scope, proof.documentation, proof.target, proof.effect, proof.paging],
      ["v1.0", "POST", "Files.ReadWrite", "workbook", "me", "read", "single"]);
    assert.equal("familyEffect" in proof, false);
    const shown = JSON.parse(proof.projection);
    assert.deepEqual(Object.keys(shown), ["value", "error"]);
    assert(["number", "boolean", "string"].includes(shown.value.nullable), name);
    assert.deepEqual(shown.error, { nullable: "string" });
    const bound = JSON.parse(proof.preconditions);
    assert.deepEqual(Object.keys(bound), ["args", "ids", "consumes", "body", "workbookHelpers"]);
    assert.deepEqual(Object.keys(bound.body), keys);
    assert.deepEqual(Object.keys(bound.args), ["driveId", "driveItemId", ...Object.values(bound.body)]);
    for (const kind of Object.values(bound.args).slice(2)) assert(["number", "boolean", "text"].includes(kind as string), name);
    assert.deepEqual(bound.ids, { "driveItem-id": "driveItemId" });
    for (const step of bound.workbookHelpers) assert.deepEqual([step.consumer, step.authority], [proof.sourceId, proof.transportId]);
    assert.doesNotMatch(proof.preconditions, /"persistChanges":true|Files\.Read"|\/drives\/|root:|address|formula|values/);
    assert.match(proof.reason, new RegExp("names exactly the arguments " + keys.join(", ") + "\\."));
    assert.match(proof.reason, /and with no cell, range or formula, inside one session opened with persistChanges false/);
    assert.match(proof.reason, new RegExp("The /drives operation row for " + name + " stays pending, and nothing was verified live\\.$"));
  }
  assert.deepEqual([typed("isEven").proof.projection, typed("isEven").bound.args.number], [
    JSON.stringify({ value: { nullable: "boolean" }, error: { nullable: "string" } }), "number"]);
  assert.deepEqual(typed("not").bound.args.logical, "boolean");
  assert.deepEqual([typed("accrInt").bound.args.calcMethod, typed("accrInt").bound.args.basis, typed("accrInt").proof.projection], [
    "boolean", "number", JSON.stringify({ value: { nullable: "number" }, error: { nullable: "string" } })]);
  assert.deepEqual([typed("left").bound.args, typed("left").bound.body, typed("left").proof.projection], [
    { driveId: "driveId", driveItemId: "driveItemId", text: "text", numChars: "number" }, { text: "text", numChars: "numChars" },
    JSON.stringify({ value: { nullable: "string" }, error: { nullable: "string" } })]);
  assert.deepEqual([typed("exact").bound.args.text1, typed("exact").proof.projection], [
    "text", JSON.stringify({ value: { nullable: "boolean" }, error: { nullable: "string" } })]);
  assert.match(typed("left").proof.reason, /typed as text text, numChars number with a string result, and with no cell/);

  const decisions = new Map(resolveTyped().map(decision => [decision.sourceId, decision]));
  for (const proof of typedProofs) {
    const decision = decisions.get(proof.sourceId);
    assert.deepEqual([decision?.kind, decision?.transportId, decision?.evidence],
      ["omission", proof.kind !== "excluded" && proof.transportId, "workbook"]);
    assert.deepEqual(decision?.preflights, helperRows.map(row => row.id));
  }
  assert.equal([...decisions.values()].filter(decision => decision.transportId?.startsWith("excel.functions.")).length, 116 + 115);
});

test("a typed calculator proof fails when its types, body, result, scope or transport differ from the calculator", () => {
  const only = (name: string, change: Partial<Resolution>) => (proof: Resolution) =>
    (proof.kind !== "excluded" && proof.transportId === "excel.functions." + name ? { ...proof, ...change } as Resolution : proof);
  const left = typed("left").proof;
  const even = typed("isEven").proof;
  const accrued = typed("accrInt").proof;
  // A typed proof cannot stand on the registered reads alone, and its row needs its own scope entry.
  assert.throws(() => resolveTyped(proof => proof, registered), /unregistered transport/);
  assert.throws(() => resolveTyped(proof => proof, typedRegistered.filter(read => read.id !== left.transportId)), /unregistered transport/);
  assert.throws(() => resolveTyped(proof => proof, typedRegistered, new Map([...typedPages].filter(([key]) => key !== left.sourceId))),
    /missing delegated scope/);
  assert.throws(() => resolveTyped(only("left", { scope: "Files.Read" })), /missing delegated scope/);
  for (const [name, proof, found, changed] of [
    ["left", left, "\"text\":\"text\",\"numChars\":\"number\"", "\"text\":\"number\",\"numChars\":\"number\""],
    ["left", left, "\"numChars\":\"number\"", "\"numChars\":\"text\""],
    ["left", left, "\"numChars\":\"numChars\"", "\"numChars\":\"text\""],
    ["left", left, "\"body\":{", "\"body\":{\"formula\":\"text\","],
    ["left", left, "\"persistChanges\":false", "\"persistChanges\":true"],
    ["isEven", even, "\"number\":\"number\"", "\"number\":\"boolean\""],
    ["accrInt", accrued, "\"calcMethod\":\"boolean\"", "\"calcMethod\":\"number\""],
    ["accrInt", accrued, "\"basis\":\"basis\",", ""],
  ] as const) {
    assert.notEqual(proof.preconditions.replace(found, changed), proof.preconditions, found);
    assert.throws(() => resolveTyped(only(name, { preconditions: proof.preconditions.replace(found, changed) })), /mismatched preconditions/, found);
  }
  for (const [name, result] of [["left", "number"], ["isEven", "number"], ["exact", "string"], ["accrInt", "boolean"]] as const) {
    assert.throws(() => resolveTyped(only(name, { projection: JSON.stringify({ value: { nullable: result }, error: { nullable: "string" } }) })),
      /mismatched projection/, name);
  }
  assert.throws(() => resolveTyped(only("left", { transportId: typed("right").proof.transportId })), /mismatched authority/);
  assert.throws(() => resolveTyped(only("left", { transportId: "excel.functions.abs" })), /mismatched authority/);
  assert.throws(() => resolveTyped(only("left", { path: drives + "/functions/left" })), /source route mismatch/);
  assert.throws(() => resolveTyped(only("left", { path: byPath + "/functions/left" })), /source route mismatch/);
  assert.throws(() => resolveTyped(only("left", { effect: "write" })), /mismatched effect/);
  assert.throws(() => resolveTyped(only("left", { paging: "page" })), /mismatched paging/);
  assert.throws(() => resolve([...readProofs, ...typedProofs.filter(proof => proof !== left)], typedRegistered, typedSources, typedPages),
    /lacks primary proof/);
});

test("the held days360 calculator matches the proof it carries once enrolled, with method given as european", () => {
  const proof = typedProof("days360");
  assert(proof && proof.kind === "omission");
  for (const name of ["pmt", "rept", "now", "constructor", "toString", "DAYS360"]) assert.equal(typedProof(name), undefined, name);
  for (const listed of typedProofs) {
    assert.deepEqual(typedProof(listed.kind === "excluded" ? "" : listed.transportId.slice("excel.functions.".length)), listed);
  }
  assert.deepEqual([proof.sourceId, proof.transportId, proof.authority, proof.path, proof.scope, proof.effect, proof.paging], [
    "v1.0:resources/workbook.md#POST " + own + "/functions/days360", "excel.functions.days360", "excel.functions.days360",
    own + "/functions/days360", "Files.ReadWrite", "read", "single"]);
  const bound = JSON.parse(proof.preconditions);
  assert.deepEqual([bound.args, bound.body, proof.projection], [
    { driveId: "driveId", driveItemId: "driveItemId", startDate: "number", endDate: "number", european: "boolean" },
    { startDate: "startDate", endDate: "endDate", method: "european" },
    JSON.stringify({ value: { nullable: "number" }, error: { nullable: "string" } })]);
  assert.match(proof.reason, /names exactly the arguments startDate, endDate, method\./);
  assert.match(proof.reason, /with a number result, with method given by the caller as european, and with no cell, range or formula,/);

  const row = functionPage("days360");
  const held = trustedReads([...driveReads, ...reads, dayCountCalculation]);
  const rows = [...sources, row];
  const scopes = new Map([...pages, [row.id, row.scopes] as const]);
  const decision = resolve([...readProofs, proof], held, rows, scopes).find(entry => entry.sourceId === proof.sourceId);
  assert.deepEqual([decision?.kind, decision?.transportId, decision?.evidence, decision?.preflights],
    ["omission", "excel.functions.days360", "workbook", helperRows.map(entry => entry.id)]);

  const edit = (change: (parsed: typeof bound) => void): Resolution => {
    const parsed = JSON.parse(proof.preconditions);
    change(parsed);
    return { ...proof, preconditions: JSON.stringify(parsed) };
  };
  const identity = edit(parsed => {
    parsed.args = { driveId: "driveId", driveItemId: "driveItemId", startDate: "number", endDate: "number", method: "boolean" };
    parsed.body.method = "method";
  });
  const numbered = edit(parsed => { parsed.args.european = "number"; });
  const unsent = edit(parsed => { delete parsed.body.method; });
  for (const changed of [identity, numbered, unsent]) {
    assert.throws(() => resolve([...readProofs, changed], held, rows, scopes), /mismatched preconditions/);
  }
  assert.throws(() => resolve([...readProofs, proof], trustedReads([...driveReads, ...reads]), rows, scopes), /unregistered transport/);
  assert.throws(() => resolve([...readProofs, proof], held, rows, new Map(pages)), /missing delegated scope on cited page/);
});

test("each calculator proof is the sole decision for its function row and leaves the /drives row pending", () => {
  assert.equal(functionProofs.length, 116);
  for (const [index, proof] of functionProofs.entries()) {
    const name = functionNames[index]!;
    const keys = numericFunctions[name]!;
    assert(proof.kind === "omission");
    assert.deepEqual([proof.sourceId, proof.transportId, proof.authority, proof.path],
      [functionRows[index]!.id, "excel.functions." + name, "excel.functions." + name, own + "/functions/" + name]);
    assert.deepEqual([proof.version, proof.method, proof.scope, proof.documentation, proof.target, proof.effect, proof.paging],
      ["v1.0", "POST", "Files.ReadWrite", "workbook", "me", "read", "single"]);
    assert.equal("familyEffect" in proof, false);
    assert.equal(proof.projection, JSON.stringify({ value: { nullable: "number" }, error: { nullable: "string" } }));
    const bound = JSON.parse(proof.preconditions);
    assert.deepEqual(Object.keys(bound), ["args", "ids", "consumes", "body", "workbookHelpers"]);
    assert.deepEqual(Object.entries(bound.args), [["driveId", "driveId"], ["driveItemId", "driveItemId"], ...keys.map(key => [key, "number"])]);
    assert.deepEqual(Object.entries(bound.body), keys.map(key => [key, key]));
    assert.deepEqual(bound.ids, { "driveItem-id": "driveItemId" });
    for (const step of bound.workbookHelpers) assert.deepEqual([step.consumer, step.authority], [proof.sourceId, proof.transportId]);
    assert.doesNotMatch(proof.preconditions, /"persistChanges":true|Files\.Read"|\/drives\/|root:|address|formula|values/);
    assert.match(proof.reason, new RegExp("names exactly the arguments " + keys.join(", ") + "\\."));
    assert.match(proof.reason, new RegExp("The /drives operation row for " + name + " stays pending, and nothing was verified live\\.$"));
  }
  const decisions = new Map(resolve(readProofs).map(decision => [decision.sourceId, decision]));
  for (const [index, proof] of functionProofs.entries()) {
    const decision = decisions.get(proof.sourceId);
    assert.deepEqual([decision?.kind, decision?.transportId, decision?.evidence],
      ["omission", "excel.functions." + functionNames[index], "workbook"]);
    assert.deepEqual(decision?.preflights, helperRows.map(row => row.id));
    assert.equal(decisions.get(driveFunctions[index]!.id)?.kind, "pending", driveFunctions[index]!.id);
  }
  assert.equal([...decisions.values()].filter(decision => decision.transportId?.startsWith("excel.functions.")).length, 116);
});

test("a calculator proof fails when its page scope, route, body, effect, transport or session steps differ", () => {
  const at = 8 + functionNames.indexOf("pmt");
  const other = 8 + functionNames.indexOf("abs");
  const pmt = readProofs[at];
  const abs = readProofs[other];
  assert(pmt && abs && pmt.kind === "omission" && abs.kind === "omission");
  const row = functionRows[at - 8]!;
  assert.throws(() => resolve(readProofs, trustedReads([...driveReads, ...reads.slice(0, 3)])), /unregistered transport/);
  assert.throws(() => resolve(readProofs, registered.filter(read => read.id !== pmt.transportId)), /unregistered transport/);
  assert.throws(() => resolve(replace(at, { scope: "Files.Read" })), /missing delegated scope/);
  assert.throws(() => resolve(readProofs, registered, sources, new Map([...pages].filter(([key]) => key !== row.id))),
    /missing delegated scope/);
  assert.throws(() => resolve(readProofs, registered, sources, new Map([...pages, [row.id, ["Files.Read"]]])), /missing delegated scope/);
  assert.throws(() => resolve(replace(at, { path: drives + "/functions/pmt" })), /source route mismatch/);
  assert.throws(() => resolve(replace(at, { path: byPath + "/functions/pmt" })), /source route mismatch/);
  assert.throws(() => resolve(replace(at, { path: abs.path })), /source route mismatch/);
  assert.throws(() => resolve(replace(at, { method: "GET" })), /source route mismatch/);
  assert.throws(() => resolve(replace(at, { version: "beta" })), /source route mismatch/);
  assert.throws(() => resolve(replace(at, { documentation: "workbook-createsession" })), /unrelated documentation/);
  assert.throws(() => resolve(replace(at, { transportId: abs.transportId })), /mismatched authority/);
  assert.throws(() => resolve(replace(at, { transportId: "excel.worksheets.list" })), /mismatched method/);
  assert.throws(() => resolve(replace(at, { authority: abs.authority })), /mismatched authority/);
  assert.throws(() => resolve(replace(at, { paging: "page" })), /mismatched paging/);
  assert.throws(() => resolve(replace(at, { projection: JSON.stringify({ value: "number" }) })), /mismatched projection/);
  assert.throws(() => resolve(replace(at, { effect: "write" })), /mismatched effect/);
  assert.throws(() => resolve(replace(at, { familyEffect: "calculate" } as Partial<Resolution>)), /source effect mismatch/);
  for (const [found, changed] of [["\"persistChanges\":false", "\"persistChanges\":true"], ["\"rate\":\"number\"", "\"rate\":\"string\""],
    ["\"fv\":\"fv\"", "\"fv\":\"pv\""], ["\"body\":{", "\"body\":{\"address\":\"address\","], ["files.drives.list", "files.other"],
    ["\"nper\":\"nper\",", ""]] as const) {
    assert.notEqual(pmt.preconditions.replace(found, changed), pmt.preconditions, found);
    assert.throws(() => resolve(replace(at, { preconditions: pmt.preconditions.replace(found, changed) })), /mismatched preconditions/, found);
  }
  assert.throws(() => resolve(replace(at, { preconditions: abs.preconditions })), /mismatched preconditions/);
  for (const kind of ["alternate", "twin", "alias", "selected"] as const) {
    assert.throws(() => resolve(replace(at, { kind } as Partial<Resolution>)), /source effect mismatch/, kind);
  }
  assert.throws(() => resolve(readProofs.filter(proof => proof !== pmt)), /lacks primary proof/);
  // Another function's whole proof cannot stand in for this row, and the /drives row cannot borrow this one.
  assert.throws(() => resolve(replace(at, { ...abs, sourceId: pmt.sourceId, path: pmt.path })), /different family task/);
  const borrowed = { sourceId: driveFunctions[at - 8]!.id, path: drives + "/functions/pmt", target: "drives" };
  assert.throws(() => resolve([...readProofs, { ...pmt, ...borrowed }]), /unrelated documentation/);
  assert.throws(() => resolve(replace(at, borrowed)), /unrelated documentation/);
  for (const missing of helperRows) {
    assert.throws(() => resolve(functionProofs, registered.filter(read => /^(excel\.functions|files)\./.test(read.id)),
      sources.filter(source => source !== missing)), /unverified workbook helper/);
  }
});

test("each worksheet, table and range proof restates its own page, typed reference and bounded address", () => {
  assert.equal(selectionProofs.length, 39);
  assert.deepEqual(selectionProofs.map(proof => [proof.kind, proof.kind !== "excluded" && proof.transportId, proof.sourceId]),
    selected.flatMap(([suffix, slug, path, beta, twin]) => [
      ["omission", "excel." + suffix, "v1.0:api/" + slug + ".md#GET " + path],
      ...(beta ? [["alternate", "excel." + suffix, "beta:api/" + slug + ".md#GET " + path]] : []),
      ...(twin ? [["twin", "excel." + suffix, "v1.0:api/" + twin + ".md#GET " + path]] : []),
    ]));
  for (const proof of selectionProofs) {
    assert(proof.kind !== "excluded");
    const [suffix, slug, path] = selected.find(([name]) => "excel." + name === proof.transportId)!;
    const listed = suffix.endsWith(".list");
    const table = path.startsWith(tablePath);
    const addressed = path.startsWith(cellsPath);
    const [arg, leaf, kind, from] = table ? ["tableId", "id", "excel.table", "excel.tables.list"] as const
      : ["worksheetId", "bracedGuid", "excel.worksheet", "excel.worksheets.list"] as const;
    assert.deepEqual([proof.path, proof.scope, proof.method, proof.target, proof.effect, proof.authority, proof.paging],
      [path, "Files.ReadWrite", "GET", "me", "read", proof.transportId, listed ? "page" : "single"], proof.sourceId);
    assert.equal(proof.sourceId, proof.version + ":api/" + proof.documentation + ".md#GET " + proof.path);
    assert.equal("familyEffect" in proof, false);
    const bound = JSON.parse(proof.preconditions);
    assert.deepEqual(Object.keys(bound), ["args", "ids", "consumes", ...(unselected.has(suffix) ? ["skipSelect"] : []), "workbookHelpers"]);
    assert.deepEqual(bound.args, { driveId: "driveId", driveItemId: "driveItemId", [arg]: leaf, ...(addressed && { address: "a1" }) });
    assert.deepEqual(bound.ids, { "driveItem-id": "driveItemId", "id|name": arg });
    assert.deepEqual(Object.keys(bound.consumes), ["driveId", "driveItemId", arg]);
    assert.deepEqual(bound.consumes[arg], { kind, from: [from], parents: ["driveId", "driveItemId"] });
    assert.equal(bound.skipSelect, unselected.has(suffix) ? true : undefined);
    for (const step of bound.workbookHelpers) {
      assert.deepEqual([step.consumer, step.authority], ["v1.0:api/" + slug + ".md#GET " + path, proof.transportId]);
    }
    assert.doesNotMatch(proof.preconditions, /"persistChanges":true|Files\.Read"|\/drives\/|root:|formula/);
    if (proof.kind === "alternate") {
      assert.match(proof.reason, /work or school accounts only, and the read never serves personal accounts/);
      assert.match(proof.reason, /single request with the same projection and no continuation/);
      assert.match(proof.reason, /A direct beta operation is not proven, and nothing was verified live\.$/);
    }
    if (proof.kind !== "omission") continue;
    assert.match(proof.reason, /with Files\.ReadWrite for delegated work or school accounts and an optional Workbook-Session-Id header/);
    assert.match(proof.reason, new RegExp("only by a typed reference from the registered " + from.replaceAll(".", "\\.") +
      " read of the same workbook\\."));
    assert.match(proof.reason, /Nothing was verified live\.$/);
    assert.equal(/one bounded plain A1 address/.test(proof.reason), addressed, proof.sourceId);
    assert.equal(/no \$select is sent/.test(proof.reason), unselected.has(suffix), proof.sourceId);
    assert.equal(/single request that fails on any continuation link/.test(proof.reason), listed, proof.sourceId);
    assert.equal(/spells that reference \{id\}/.test(proof.reason), suffix === "worksheet.pivotTables.list", proof.sourceId);
  }
  assert.equal(selectionProofs.filter(proof => proof.kind === "alternate").length, 15);
  assert.equal(selectionProofs.filter(proof => proof.kind === "twin").length, 5);
  const decisions = new Map(resolve(readProofs).map(decision => [decision.sourceId, decision]));
  for (const row of heldSelections) assert.equal(decisions.get(row.id)?.kind, "pending", row.id);
  assert.equal([...decisions.values()].filter(decision => decision.kind !== "pending" && decision.transportId &&
    selected.some(([suffix]) => "excel." + suffix === decision.transportId)).length, 39);
});

test("a worksheet, table or range proof fails when its page, reference, address, projection, paging or producer differs", () => {
  const at = (suffix: string, kind = "omission") =>
    readProofs.findIndex(proof => proof.kind !== "excluded" && proof.kind === kind && proof.transportId === "excel." + suffix);
  const index = { range: at("worksheet.range.get"), used: at("worksheet.usedRange.get"), rows: at("table.rows.list"),
    table: at("table.get"), charts: at("worksheet.charts.list", "twin"), beta: at("worksheet.range.get", "alternate") };
  const [range, used, rows, table, charts] = [index.range, index.used, index.rows, index.table, index.charts].map(i => readProofs[i]);
  assert(range && used && rows && table && charts);
  assert(range.kind === "omission" && used.kind === "omission" && rows.kind === "omission" && table.kind === "omission" &&
    charts.kind === "twin");
  assert.throws(() => resolve(readProofs, registered.filter(read => read.id !== range.transportId)), /unregistered transport/);
  assert.throws(() => resolve(readProofs.filter(proof => proof !== range)), /lacks primary proof/);
  for (const at of [index.range, index.beta, index.charts]) {
    assert.throws(() => resolve(replace(at, { scope: "Files.Read" })), /missing delegated scope/);
  }
  for (const key of ["v1.0:api/range-get.md", "beta:api/range-get.md", "v1.0:api/chart-list.md"]) {
    assert.throws(() => resolve(readProofs, registered, sources, new Map([...pages].filter(([name]) => name !== key))),
      /missing delegated scope/, key);
    assert.throws(() => resolve(readProofs, registered, sources, new Map([...pages, [key, ["Files.Read"]]])),
      /missing delegated scope/, key);
  }
  const swaps: readonly (readonly [number, string, string])[] = [
    [index.range, "\"worksheetId\":\"bracedGuid\"", "\"worksheetId\":\"id\""],
    [index.range, "\"from\":[\"excel.worksheets.list\"]", "\"from\":[\"excel.tables.list\"]"],
    [index.range, "\"kind\":\"excel.worksheet\"", "\"kind\":\"excel.table\""],
    [index.range, "\"parents\":[\"driveId\",\"driveItemId\"]", "\"parents\":[\"driveId\"]"],
    [index.range, ",\"address\":\"a1\"", ""], [index.range, "\"address\":\"a1\"", "\"address\":\"string\""],
    [index.range, "\"id|name\":\"worksheetId\"", "\"id|name\":\"worksheetId\",\"address\":\"address\""],
    [index.range, "\"persistChanges\":false", "\"persistChanges\":true"], [index.range, "files.drives.list", "files.other"],
    [index.range, "\"workbookHelpers\"", "\"skipSelect\":true,\"workbookHelpers\""],
    [index.range, "range-get", "worksheet-usedrange"],
    [index.used, "\"skipSelect\":true,", ""], [index.table, "\"tableId\":\"id\"", "\"tableId\":\"bracedGuid\""],
    [index.table, "\"from\":[\"excel.tables.list\"]", "\"from\":[\"excel.worksheet.tables.list\"]"],
  ];
  for (const [at, found, changed] of swaps) {
    const proof = readProofs[at];
    assert(proof && proof.kind !== "excluded");
    assert.notEqual(proof.preconditions.replace(found, changed), proof.preconditions, found);
    assert.throws(() => resolve(replace(at, { preconditions: proof.preconditions.replace(found, changed) })),
      /mismatched preconditions/, found);
  }
  assert.throws(() => resolve(replace(index.range, { preconditions: used.preconditions })), /mismatched preconditions/);
  assert.throws(() => resolve(replace(index.range, { paging: "page" })), /mismatched paging/);
  assert.throws(() => resolve(replace(index.rows, { paging: "single" })), /mismatched paging/);
  assert.throws(() => resolve(replace(index.range, { projection: table.projection })), /mismatched projection/);
  assert.throws(() => resolve(replace(index.rows, { projection: JSON.stringify({ index: "number", values: [["string"]] }) })),
    /mismatched projection/);
  assert.throws(() => resolve(replace(index.range, { effect: "write" })), /mismatched effect/);
  assert.throws(() => resolve(replace(index.range, { method: "POST" })), /source route mismatch/);
  assert.throws(() => resolve(replace(index.range, { version: "beta" })), /source route mismatch/);
  for (const path of [used.path, table.path, sheetPath + "/range", byPath + "/worksheets/{}/range(address='<address>')",
    own + "/names/{}/range", tablePath + "/columns/{}/range", sheetPath + "/tables/{}/range"]) {
    assert.throws(() => resolve(replace(index.range, { path })), /source route mismatch/, path);
  }
  assert.throws(() => resolve(replace(index.table, { path: sheetPath })), /source route mismatch/);
  assert.throws(() => resolve(replace(index.range, { transportId: used.transportId })), /mismatched authority/);
  assert.throws(() => resolve(replace(index.range, { authority: used.authority })), /mismatched authority/);
  // A second page, a beta page of another name and a /drives row cannot borrow a proven request.
  for (const [kind, rejection] of [["twin", /invalid documentation twin/], ["alternate", /invalid alternate/]] as const) {
    assert.throws(() => resolve([...readProofs, { ...charts, kind, version: "beta",
      sourceId: "beta:api/chart-list.md#GET " + charts.path }]), rejection);
  }
  assert.throws(() => resolve([...readProofs, { ...used, kind: "alternate", version: "beta",
    sourceId: "beta:api/worksheet-usedrange.md#GET " + sheetPath + "/UsedRange" }]), /source route mismatch/);
  assert.throws(() => resolve([...readProofs, { ...range, kind: "alias", target: "drives", path: driveRange.path!,
    sourceId: driveRange.id }]), /unrelated documentation/);
  assert.throws(() => resolve(replace(index.range, { sourceId: driveRange.id, path: driveRange.path!, target: "drives" })),
    /unrelated documentation/);
  // Without the registered list read of the same workbook there is no typed reference to consume.
  for (const producer of ["excel.worksheets.list", "excel.tables.list"]) {
    assert.throws(() => resolve(readProofs.filter(proof => proof.kind === "excluded" || proof.transportId !== producer),
      registered.filter(read => read.id !== producer)), /missing workbook list producer/, producer);
  }
  const listed = new Set(["excel.worksheets.list", "excel.tables.list", "excel.names.list", "excel.worksheet.get"]);
  for (const missing of helperRows) {
    assert.throws(() => resolve([...listProofs, ...selectionProofs.slice(0, 2)], registered.filter(read => listed.has(read.id) ||
      read.id.startsWith("files.")), sources.filter(source => source !== missing)), /unverified workbook helper/);
  }
});// The two workbook changes are resolved against a registry that carries them, whatever the shipped registry holds.
const changeRows = [
  ["beta", "workbookcomment-post-comments", "POST " + own + "/comments"],
  ["v1.0", "worksheetcollection-add", "POST " + own + "/worksheets/add"],
].map(([version, slug, request]) => ({ ...page(version!, slug!, request!), request: request! }));
const changeScopes = new Map([...pages, ...changeRows.map(row =>
  [row.version + ":api/" + [row.documentation].flat()[0] + ".md", row.scopes] as const)]);
const withChanges = [...registered, ...trustedChanges(changes, registered)];
function change(proofs: readonly Resolution[], transports: Parameters<typeof resolveSources>[2] = withChanges,
  rows: readonly Source[] = [...sources, ...changeRows], scopes = changeScopes) {
  return resolve(proofs, transports, rows, scopes);
}

test("each workbook change proof names its own page and the pinned reads it repeats first", () => {
  assert(Object.isFrozen(changeProofs));
  assert.equal(changeProofs.length, 2);
  // A change proof is active only while its change is registered.
  const active = extraChanges.filter(entry => entry.operation.op.startsWith("excel.")).map(entry => entry.operation.op);
  assert.deepEqual(resolutions.slice(163 + typedProofs.length).map(proof => proof.kind !== "excluded" && proof.transportId), active);
  assert.deepEqual(changeRows.map(row => decide(row)), [
    { task: "create comment", effect: "post", target: "own drive, item by ID: workbook" },
    { task: "add worksheet", effect: "create", target: "own drive, item by ID: workbook" },
  ]);
  const fileCheck = helperRows[0]!.id;
  const lookups = [[sheetPath, cellsPath].map((path, index) => "v1.0:api/" + ["worksheet-get", "range-get"][index] + ".md#GET " + path),
    ["v1.0:api/workbook-list-worksheets.md#" + lists.worksheets]];
  const decisions = new Map(change([...readProofs, ...changeProofs]).map(decision => [decision.sourceId, decision]));
  for (const [index, proof] of changeProofs.entries()) {
    assert(proof.kind === "omission" && proof.preflights);
    const row = changeRows[index]!;
    const entry = changes[index]!;
    assert.deepEqual([proof.sourceId, proof.transportId, proof.authority, proof.version + ":" + proof.method + " " + proof.path],
      [row.id, entry.operation.op, entry.operation.op, row.version + ":" + row.request]);
    assert.deepEqual([proof.scope, proof.target, proof.effect, proof.paging, proof.familyEffect],
      ["Files.ReadWrite", "me", "write", "single", index ? "create" : "post"]);
    assert.match(proof.reason, /with Files\.ReadWrite/);
    assert.match(proof.reason, /file metadata is checked on both sides/);
    assert.match(proof.reason, /Nothing was verified live\.$/);
    assert.doesNotMatch(proof.preconditions, /"persistChanges":true|Files\.Read"|\/drives\/|root:/);
    assert.deepEqual(proof.preflights.map(check => [check.sourceId, check.transportId, check.consumer, check.version, check.method,
      check.effect, check.scope]), lookups[index]!.map((id, at) => [id, entry.preflights[at]!.id, entry.transport.operationId,
      "v1.0", "GET", "read", "Files.ReadWrite"]));
    for (const check of proof.preflights) assert(check.reason.length > 40 && check.sourceId.endsWith(" " + check.path));
    assert.deepEqual(decisions.get(row.id), { sourceId: row.id, kind: "omission", transportId: entry.operation.op,
      reason: proof.reason, evidence: row.documentation, preflights: [fileCheck, ...lookups[index]!] });
  }
  assert.match(changeProofs[0]!.kind !== "excluded" ? changeProofs[0]!.reason : "", /work or school accounts only.*no pinned request removes a comment/);
  assert.deepEqual(changeProofs[1]!.kind !== "excluded" && changeProofs[1]!.preflights?.map(check => check.paging), ["page"]);
});

test("a workbook change proof fails when its registration, page, effect or any repeated read differs", () => {
  const [comment, sheet] = changeProofs;
  assert(comment && sheet && comment.kind === "omission" && sheet.kind === "omission" && comment.preflights && sheet.preflights);
  const base = readProofs;
  const listed = sheet.preflights[0]!;
  const failures: readonly (readonly [RegExp, () => unknown])[] = [
    [/unregistered transport/, () => change([...base, ...changeProofs], registered)],
    [/registered transport lacks primary proof/, () => change([...base, comment])],
    [/unreviewed action source/, () => change([...base, { ...comment, familyEffect: "create" }, sheet])],
    [/unreviewed action source/, () => change([...base, comment, { ...sheet, familyEffect: "post" }])],
    [/unreviewed action source/, () => change([...base, comment, { ...sheet, familyEffect: undefined }])],
    [/missing or duplicate preflight/, () => change([...base, { ...comment, preflights: comment.preflights!.slice(0, 1) }, sheet])],
    [/missing or duplicate preflight/, () => change([...base, { ...comment, preflights: undefined }, sheet])],
    [/incorrect preflight binding/, () => change([...base, { ...comment, preflights: [...comment.preflights!].reverse() }, sheet])],
    [/unexpected action lookup/, () => change([...base, comment, { ...sheet,
      preflights: [{ ...listed, sourceId: "v1.0:api/worksheet-list.md#" + lists.worksheets }] }])],
    [/incorrect preflight binding/, () => change([...base, comment, { ...sheet,
      preflights: [{ ...listed, consumer: changes[0]!.transport.operationId }] }])],
    [/incorrect preflight binding/, () => change([...base, comment, { ...sheet, preflights: [{ ...listed, reason: "" }] }])],
    [/mismatched paging/, () => change([...base, comment, { ...sheet, preflights: [{ ...listed, paging: "single" }] }])],
    [/missing delegated scope/, () => change([...base, { ...comment, scope: "Files.Read" }, sheet])],
    [/missing delegated scope/, () => change([...base, ...changeProofs], withChanges, [...sources, ...changeRows], pages)],
    [/source route mismatch/, () => change([...base, { ...comment, version: "v1.0" }, sheet])],
    [/source route mismatch/, () => change([...base, { ...comment, path: own + "/comments/{}/replies" }, sheet])],
    [/source route mismatch/, () => change([...base, comment, { ...sheet, method: "GET" }])],
    [/mismatched projection/, () => change([...base, { ...comment, projection: "[]" }, sheet])],
    [/mismatched preconditions/, () => change([...base, { ...comment,
      preconditions: comment.preconditions.replace("workbookComment", "newWorksheet") }, sheet])],
    [/invalid navigation alias/, () => change([...base, { ...comment, kind: "alias" } as Resolution, sheet])],
    [/untrusted or excluded transport source/, () => change([...base, ...changeProofs], withChanges, [...sources, changeRows[1]!])],
    [/untrusted or excluded transport source/, () => change([...base, ...changeProofs], withChanges,
      [...sources.filter(source => source.id !== comment.preflights![1]!.sourceId), ...changeRows])],
    [/unverified workbook helper/, () => change([...base, ...changeProofs], withChanges,
      [...sources.filter(source => source !== helperRows[0]), ...changeRows])],
  ];
  for (const [index, [rejection, run]] of failures.entries()) assert.throws(run, rejection, String(index));
});
