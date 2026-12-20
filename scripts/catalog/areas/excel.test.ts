import assert from "node:assert/strict";
import test from "node:test";
import { classify, documentationSource, review, type Source } from "../families.ts";
import { resolveSources, trustedReads, type Resolution } from "../resolution.ts";
import { reads } from "../../../packages/graph/src/reads/excel.ts";
import { reads as fileReads } from "../../../packages/graph/src/reads/files.ts";
import { numericFunctions } from "../../../packages/graph/src/numeric-functions.ts";
import { area, resolutions } from "./excel.ts";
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
const helperRows = [
  page("v1.0", "driveitem-get", "GET /me/drive/items/{}", ["Files.Read", "Files.ReadWrite"], "Files"),
  page("v1.0", "workbook-createsession", "POST " + own + "/createSession"),
  page("v1.0", "workbook-closesession", "POST " + own + "/closeSession"),
];
const unproven = [
  page("v1.0", "workbook-list-tables", lists.tables, ["Files.Read"]), page("beta", "workbook-list-tables", lists.tables),
  page("beta", "worksheet-list", lists.worksheets), operation("GET", "/worksheets"),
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
  page("v1.0", "nameditem-list", lists.names), ...helperRows, ...unproven, ...functionRows, ...driveFunctions,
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
const driveProofs = fileProofs.filter(proof => carried.has(proof.sourceId));
const excelReads = trustedReads(reads);
const registered = trustedReads([...driveReads, ...reads]);
const compared = ["method", "scope", "target", "effect", "authority", "projection", "paging", "preconditions"] as const;
const listProofs = resolutions.slice(0, 8);
const functionProofs = resolutions.slice(8);

// One group per row keeps every row under its own classified family without needing a row for every rule.
function resolve(proofs: readonly Resolution[], transports = registered, rows: readonly Source[] = sources, scopes = pages) {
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
  return resolutions.map((proof, at) => (at === index ? { ...proof, ...change } as Resolution : proof));
}

test("Excel proofs require registered workbook reads", () => {
  assert.deepEqual(driveReads.map(read => read.transport.id), ["files.drives.list", "files.drive.root.children.list", "files.drive.item.get",
    "files.drive.item.children.list", "files.drive.item.versions.list"]);
  assert.equal(driveProofs.length, 6);
  assert.throws(() => resolve(resolutions, trustedReads(driveReads)), /unregistered transport/);
  assert.equal(resolve([], trustedReads(driveReads)).filter(d => d.kind !== "pending" && !d.transportId?.startsWith("files.")).length, 0);
});

test("list proofs name only the eight list pages that carry their own Files.ReadWrite evidence", () => {
  assert.equal(Object.isFrozen(resolutions), true);
  assert.equal(resolutions.length, 124);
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
    ...functionNames.map(name => "excel.functions." + name)]);
  assert.equal(new Set(resolutions.map(proof => proof.sourceId)).size, 124);
  for (const read of excelReads) {
    const proofs = resolutions.filter(proof => proof.kind !== "excluded" && proof.transportId === read.id);
    const [primary] = proofs;
    assert(primary && primary.kind === "omission" && primary.sourceId === read.operationId, read.id);
    assert.deepEqual([primary.version, primary.documentation, primary.path],
      [read.version, read.documentation, read.path.replace("{driveItem-id}", "{}")]);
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
  const decisions = new Map(resolve(resolutions).map(decision => [decision.sourceId, decision]));
  for (const proof of resolutions) {
    const decision = decisions.get(proof.sourceId);
    assert(proof.kind !== "excluded" && decision);
    assert.deepEqual([decision.kind, decision.transportId, decision.evidence], [proof.kind, proof.transportId, proof.documentation]);
    assert.deepEqual(decision.preflights, proof.kind === "omission" ? helperRows.map(row => row.id) : undefined);
  }
  for (const row of [...helperRows, ...unproven]) assert.equal(decisions.get(row.id)?.kind, "pending", row.id);
  const [sheet, , , table] = listProofs;
  assert(sheet && table && sheet.kind !== "excluded" && table.kind !== "excluded");
  assert.throws(() => resolve([]), /lacks primary proof/);
  assert.throws(() => resolve(resolutions.filter(proof => proof.kind !== "omission")), /lacks primary proof/);
  assert.throws(() => resolve(replace(0, { scope: "Files.Read" })), /missing delegated scope/);
  for (const [found, changed] of [["\"persistChanges\":false", "\"persistChanges\":true"], ["files.drives.list", "files.other"]] as const) {
    assert.throws(() => resolve(replace(0, { preconditions: sheet.preconditions.replace(found, changed) })), /mismatched preconditions/);
  }
  assert.throws(() => resolve(replace(0, { paging: "single" })), /mismatched paging/);
  assert.throws(() => resolve(replace(3, { projection: sheet.projection })), /mismatched projection/);
  assert.throws(() => resolve([...resolutions, { ...table, kind: "twin", documentation: "workbook-list-tables",
    sourceId: "v1.0:api/workbook-list-tables.md#" + lists.tables }]), /missing delegated scope/);
  for (const [kind, rejection] of [["twin", /invalid documentation twin/], ["alternate", /invalid alternate/]] as const) {
    assert.throws(() => resolve([...resolutions, { ...table, kind, version: "beta", documentation: "workbook-list-tables",
      sourceId: "beta:api/workbook-list-tables.md#" + lists.tables }]), rejection);
  }
  assert.throws(() => resolve([...resolutions, { ...sheet, kind: "alternate", version: "beta", documentation: "worksheet-list",
    sourceId: "beta:api/worksheet-list.md#" + lists.worksheets }]), /invalid alternate/);
  assert.throws(() => resolve([...resolutions, { ...sheet, kind: "alias", target: "drives", path: drives + "/worksheets",
    sourceId: "v1.0:GET /worksheets" }]), /unrelated documentation/);
  for (const missing of helperRows) {
    assert.throws(() => resolve(resolutions, registered, sources.filter(row => row !== missing)), /unverified workbook helper/);
  }
  for (const producer of ["files.drives.list", "files.drive.root.children.list", "files.drive.item.children.list"]) {
    assert.throws(() => resolve(resolutions, registered.filter(read => read.id !== producer)), /missing workbook producer/);
  }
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
    functionPage("isEven"), functionPage("isOdd"), functionPage("decimal"), functionPage("vlookup"), functionPage("sum"),
    functionPage("now"), functionPage("PMT"), functionPage("beta_inv"), functionPage("constructor"), functionPage("{function-name}"),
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
  const decisions = new Map(resolve(resolutions).map(decision => [decision.sourceId, decision]));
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
  const pmt = resolutions[at];
  const abs = resolutions[other];
  assert(pmt && abs && pmt.kind === "omission" && abs.kind === "omission");
  const row = functionRows[at - 8]!;
  assert.throws(() => resolve(resolutions, trustedReads([...driveReads, ...reads.slice(0, 3)])), /unregistered transport/);
  assert.throws(() => resolve(resolutions, registered.filter(read => read.id !== pmt.transportId)), /unregistered transport/);
  assert.throws(() => resolve(replace(at, { scope: "Files.Read" })), /missing delegated scope/);
  assert.throws(() => resolve(resolutions, registered, sources, new Map([...pages].filter(([key]) => key !== row.id))),
    /missing delegated scope/);
  assert.throws(() => resolve(resolutions, registered, sources, new Map([...pages, [row.id, ["Files.Read"]]])), /missing delegated scope/);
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
  assert.throws(() => resolve(resolutions.filter(proof => proof !== pmt)), /lacks primary proof/);
  // Another function's whole proof cannot stand in for this row, and the /drives row cannot borrow this one.
  assert.throws(() => resolve(replace(at, { ...abs, sourceId: pmt.sourceId, path: pmt.path })), /different family task/);
  const borrowed = { sourceId: driveFunctions[at - 8]!.id, path: drives + "/functions/pmt", target: "drives" };
  assert.throws(() => resolve([...resolutions, { ...pmt, ...borrowed }]), /unrelated documentation/);
  assert.throws(() => resolve(replace(at, borrowed)), /unrelated documentation/);
  for (const missing of helperRows) {
    assert.throws(() => resolve(functionProofs, registered.filter(read => !read.id.endsWith(".list") || read.id.startsWith("files.")),
      sources.filter(source => source !== missing)), /unverified workbook helper/);
  }
});
