import { exampleDriveId as drive } from "../../src/drive-example.ts";
import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { trustedReads } from "../../../../scripts/catalog/resolution.ts";
import { numericFunctions } from "../../src/numeric-functions.ts";
import { booleanFunctions } from "../../src/boolean-functions.ts";
import { dateFunctions } from "../../src/date-functions.ts";
import { textFunctions } from "../../src/text-functions.ts";
import type { ReadContract } from "../../src/contracts.ts";
import { MailReader, type GraphGrant } from "../../src/transport.ts";
import {
  booleanCalculations, calculations, dateCalculations, dayCountCalculation, listNames, listTables, listWorksheets, reads, selections,
  textCalculations,
} from "../../src/reads/excel.ts";
import { rootChecks } from "../../src/file-evidence.ts";
import { driveRootGet, itemChildren, listDrives, rootByName, rootChildren } from "../../src/reads/files.ts";

const book = "01ABCDEF";
const args = { driveId: drive, driveItemId: book };
const item = "/v1.0/me/drive/items/" + book;
const sheetId = "{FC034FA8-F8CC-4D24-9C0A-02A81B7792A0}";
const sheet = { "@odata.id": "/workbook/worksheets(%27%7BFC034FA8%7D%27)", id: sheetId, name: "Sheet1", position: 0, visibility: "Visible" };
const table = {
  "@odata.id": "/workbook/tables(%2799%27)", id: "99", name: "Table1", showHeaders: true, showTotals: false,
  style: "TableStyleMedium2", legacyId: "1", highlightFirstColumn: true,
};
const name = { "@odata.type": "#microsoft.graph.workbookNamedItem", name: "Total", type: "Range", scope: "Workbook",
  visible: true, value: "Sheet1!$A$1", comment: "private note" };

const lists = [listWorksheets, listTables, listNames] as const;

test("three workbook list reads lead the registered set, each a documented v1.0 GET that discloses Files.ReadWrite", () => {
  assert.deepEqual(reads, [...lists, ...selections, ...calculations]);
  assert.equal(Object.isFrozen(reads), true);
  assert.equal(trustedReads(lists).length, 3);
  for (const read of lists) {
    const { transport, operation, right } = read;
    const description = right.description;
    assert.equal(transport.method, "GET");
    assert.equal(transport.version, "v1.0");
    assert.equal(transport.target, "me");
    assert.equal(transport.paging, "page");
    assert.deepEqual(right.scopes, ["Files.ReadWrite"]);
    assert.match(description, /work or school OneDrive/);
    assert.match(description, /Files\.ReadWrite, a permission that can also change your files/);
    assert.match(description, /temporary session that never saves\. It is closed afterwards or left to expire\./);
    assert.doesNotMatch(operation.js, /cursor|session/i);
    for (const text of Object.values(operation.label)) assert.ok(text.length > 0 && text.length < 40);
  }
  assert.equal(new Set(lists.flatMap(read => Object.values(read.operation.label))).size, 9);
});

test("each read sends one bounded request for the named item under the signed-in user's default drive", () => {
  const wire = [
    [listWorksheets, "/workbook/worksheets", "id,name,position,visibility"],
    [listTables, "/workbook/tables", "id,name,showHeaders,showTotals,style"],
    [listNames, "/workbook/names", "name,type,scope,visible"],
  ] as const;
  for (const [read, tail, select] of wire) {
    const { url } = read.plan(args);
    assert.equal(url.origin, "https://graph.microsoft.com");
    assert.equal(url.pathname, item + tail);
    assert.deepEqual([...url.searchParams], [["$select", select], ["$top", "5"]]);
    assert.equal(read.plan({ ...args, limit: 10 }).url.searchParams.get("$top"), "10");
    assert.doesNotMatch(url.href, /drives|root:|users|b!|session/i);
    for (const bad of [
      { ...args, limit: 0 }, { ...args, limit: 11 }, { ...args, driveId: "s!1020101jlkjl12lx" },
      { ...args, driveItemId: "root:/Book.xlsx:" }, { ...args, driveItemId: "01ABC/workbook" }, { driveItemId: book },
      { driveId: drive }, { ...args, sessionId: "cluster=A" }, { ...args, persistChanges: true }, { ...args, cursor: "x" },
      { ...args, filter: "name eq 'x'" }, { ...args, worksheetId: sheetId }, { ...args, path: "/Book.xlsx" },
    ]) assert.throws(() => read.plan(bad), { message: "invalid_arguments" }, JSON.stringify(bad));
  }
});

test("projections keep sheet, table and name metadata and drop cell content, formulas and links", () => {
  assert.deepEqual(listWorksheets.plan(args).project(sheet), { id: sheetId, name: "Sheet1", position: 0, visibility: "Visible" });
  assert.deepEqual(listTables.plan(args).project(table),
    { id: "99", name: "Table1", showHeaders: true, showTotals: false, style: "TableStyleMedium2" });
  assert.deepEqual(listNames.plan(args).project(name), { name: "Total", type: "Range", scope: "Workbook", visible: true });
  for (const id of ["FC034FA8-F8CC-4D24-9C0A-02A81B7792A0", "Sheet1", "{FC034FA8}", sheetId + "/range", 7]) {
    assert.throws(() => listWorksheets.plan(args).project({ ...sheet, id }), { message: "provider_error" }, String(id));
  }
  assert.throws(() => listTables.plan(args).project({ ...table, id: "99/rows" }), { message: "provider_error" });
  assert.throws(() => listTables.plan(args).project({ ...table, showHeaders: "yes" }), { message: "provider_error" });
  assert.throws(() => listNames.plan(args).project({ ...name, visible: 1 }), { message: "provider_error" });
});

// The file references and the three private steps every workbook request carries, bound to that request alone.
type Slot = readonly [arg: string, kind: string, producer: string, leaf: string];
const listings = [rootChildren.operation.op, "files.drive.item.children.list"];
function pinned(read: (typeof reads)[number] | (typeof selections)[number], extra: Record<string, string> = {}, slot?: Slot) {
  const { transport } = read;
  const bound = JSON.parse(transport.preconditions);
  assert.deepEqual(bound.args, { driveId: "driveId", driveItemId: "driveItemId", ...extra });
  assert.deepEqual(bound.ids, { "driveItem-id": "driveItemId", ...(slot ? { "id|name": slot[0] } : {}) });
  assert.deepEqual(bound.consumes, {
    driveId: { kind: "files.drive", from: [listDrives.operation.op] },
    // The worksheet list alone also accepts the exact root filename lookup.
    driveItemId: { kind: "files.driveItem", from: read === listWorksheets ? [...listings, rootByName.operation.op] : listings,
      parents: ["driveId"] },
    ...(slot ? { [slot[0]]: { kind: slot[1], from: [slot[2]], parents: ["driveId", "driveItemId"] } } : {}),
  });
  const root = "/me/drive/items/{driveItem-id}";
  assert.deepEqual(bound.workbookHelpers.map((step: Record<string, unknown>) =>
    [step.method, step.path, step.documentation, step.body, step.scope, step.version, step.consumer, step.authority]), [
    ["GET", root, "driveitem-get", null, "Files.ReadWrite", "v1.0", transport.operationId, transport.id],
    ["POST", root + "/workbook/createSession", "workbook-createsession", { persistChanges: false }, "Files.ReadWrite", "v1.0",
      transport.operationId, transport.id],
    ["POST", root + "/workbook/closeSession", "workbook-closesession", null, "Files.ReadWrite", "v1.0",
      transport.operationId, transport.id],
  ]);
  return bound;
}

test("every read pins the file check and a session that cannot save around its own request", () => {
  for (const read of lists) assert.equal(pinned(read).body, undefined);
  assert.deepEqual(JSON.parse(listWorksheets.transport.preconditions).produces, { field: "id", kind: "excel.worksheet" });
  assert.deepEqual(JSON.parse(listTables.transport.preconditions).produces, { field: "id", kind: "excel.table" });
  assert.equal(JSON.parse(listNames.transport.preconditions).produces, undefined);
});

const names = Object.keys(numericFunctions);

test("116 calculators, one per listed numeric function, each a full-arity POST that discloses Files.ReadWrite", () => {
  assert.equal(calculations.length, 116);
  assert.equal(Object.isFrozen(calculations), true);
  assert.deepEqual(calculations.map(read => read.operation.op), names.map(name => "excel.functions." + name));
  assert.deepEqual(reads.slice(22), calculations);
  assert.equal(trustedReads(reads).length, 138);
  assert.equal(new Set(reads.map(read => read.operation.op)).size, 138);
  assert.equal(new Set(reads.map(read => read.right.id)).size, 138);
  for (const [index, read] of calculations.entries()) {
    const name = names[index]!;
    const keys = numericFunctions[name]!;
    const { transport, operation, right } = read;
    assert.equal(operation.topic, "excel.functions");
    assert.deepEqual([transport.method, transport.version, transport.target, transport.effect, transport.paging, transport.scope],
      ["POST", "v1.0", "me", "read", "single", "Files.ReadWrite"]);
    assert.equal(transport.path, "/me/drive/items/{driveItem-id}/workbook/functions/" + name);
    assert.equal(transport.documentation, "workbook");
    assert.equal(transport.operationId, "v1.0:resources/workbook.md#POST /me/drive/items/{}/workbook/functions/" + name);
    assert.equal(transport.sideEffectFree, "Evaluate only explicit scalar arguments in a non-persistent workbook session.");
    assert.equal(transport.projection, JSON.stringify({ value: { nullable: "number" }, error: { nullable: "string" } }));
    assert.deepEqual(right.scopes, ["Files.ReadWrite"]);
    assert.deepEqual(right.requiresAny, [["files.drives.list"], ["files.drive.root.children.list", "files.drive.item.children.list"]]);
    assert.ok(right.description.startsWith("Calculate the Excel worksheet function " + name + " from the numbers you give for " +
      keys.join(", ") + ". "), name);
    assert.match(right.description, /work or school OneDrive only hosts the calculation/);
    assert.match(right.description, /names no cell, range or formula, so it sends no edit to the workbook\./);
    assert.match(right.description, /Files\.ReadWrite, a permission that can also change your files/);
    assert.match(right.description, /temporary session that never saves\. It is closed afterwards or left to expire\./);
    assert.deepEqual(operation.label, { en: "Calculate " + name, es: "Calcular " + name, ja: name + " を計算" });
    assert.ok(operation.terms.split(" ").includes(name));
    assert.equal(operation.js, JSON.stringify(operation.op) + "(args:{driveId:string,driveItemId:string," +
      keys.map(key => key + ":number").join(",") + "}):Promise<{items:{value:number|null,error:string|null}[],complete:boolean}>");
    assert.deepEqual(operation.args.required, ["driveId", "driveItemId", ...keys]);
    assert.equal(operation.args.additionalProperties, false);
    const bound = pinned(read, Object.fromEntries(keys.map(key => [key, "number"])));
    assert.deepEqual(Object.entries(bound.body), keys.map(key => [key, key]));
    assert.equal(bound.produces, undefined);
  }
  assert.equal(new Set(calculations.flatMap(read => Object.values(read.operation.label))).size, 348);
  assert.equal(new Set(calculations.map(read => read.right.limits)).size, 116);
});

test("each calculator sends its named numbers in order to its own function and refuses anything else", () => {
  for (const [index, read] of calculations.entries()) {
    const name = names[index]!;
    const keys = numericFunctions[name]!;
    const values = Object.fromEntries(keys.map((key, position) => [key, position + 0.5]));
    const step = read.plan({ ...args, ...values });
    assert.equal(step.url.href, "https://graph.microsoft.com" + item + "/workbook/functions/" + name);
    assert.equal(step.method, "POST");
    assert.equal(step.single, true);
    assert.equal(step.body, JSON.stringify(values));
    assert.doesNotMatch(step.url.href, /drives|root:|users|b!|session|[?]/i);
    const first = keys[0]!;
    const rest = Object.fromEntries(Object.entries(values).filter(([key]) => key !== first));
    for (const bad of [
      { ...args, ...rest }, { ...args, ...values, extra: 1 }, { ...args, ...values, limit: 1 }, { ...args, ...values, cursor: "x" },
      { ...args, ...values, address: "A1" }, { ...args, ...values, formula: "=1+1" }, { ...args, ...values, values: [[1]] },
      { ...args, ...values, sessionId: "cluster=A" }, { ...args, ...values, persistChanges: true },
      { ...values, driveItemId: book }, { ...values, driveId: drive }, { ...args, ...values, driveItemId: "root:/Book.xlsx:" },
      { ...args, ...values, driveItemId: book + "/workbook/functions/now" },
      ...[null, true, "2", "=1+1", "A1", [1], { address: "A1" }, Infinity, -Infinity, NaN, 1e308, -1e308, undefined]
        .map(value => ({ ...args, ...values, [first]: value })),
    ]) assert.throws(() => read.plan(bad), { message: "invalid_arguments" }, name + " " + JSON.stringify(bad));
    for (const edge of [1e307, -1e307, 0, -0.5]) {
      assert.equal(read.plan({ ...args, ...values, [first]: edge }).body, JSON.stringify({ ...values, [first]: edge }));
    }
  }
  assert.equal(calculations[names.indexOf("pmt")]!.plan({ ...args, type: 0, fv: 0, pv: 1000, nper: 12, rate: 0.05 }).body,
    '{"rate":0.05,"nper":12,"pv":1000,"fv":0,"type":0}');
  const result = calculations[0]!.plan({ ...args, number: -3.5 });
  assert.deepEqual(result.project({ value: 3.5, error: null, "@odata.context": "hidden",
    "@odata.type": "#microsoft.graph.workbookFunctionResult", "@odata.id": "/workbook/functions/abs()" }), { value: 3.5, error: null });
});

const oid = "11111111-2222-4333-8444-555555555555";
const mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const file = { id: book, name: "Budget.xlsx", size: 10, file: { mimeType: mime }, parentReference: { driveId: drive, id: "01ROOT" },
  eTag: "\"{1},1\"" };
const meta = { ...file, cTag: "\"c:{1},1\"" };
const session = "cluster=A.session=opaque";
const origin = "https://graph.microsoft.com";
const check = origin + item + "?%24select=id%2Cname%2Cfile%2Cfolder%2CremoteItem%2CparentReference%2CeTag%2Cpackage%2CcTag";

async function fixture(t: TestContext, driveType = "business", listed: Record<string, unknown> = file,
  held: readonly ReadContract[] = []) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const saved = new Map<string, string>();
  const calls: Request[] = [];
  const all = [listDrives, rootChildren, listWorksheets, listTables, listNames, ...selections, ...calculations, ...held];
  const reader = new MailReader(() => ({
    async get(_, key) { return saved.get(key); },
    async put(_, value, _expires, verify) {
      verify();
      const key = String(saved.size + 1).padStart(43, "x");
      saved.set(key, value);
      return key;
    },
  }), { exec(query, ...params) { return db.prepare(query).all(...params); } }, all);
  const grant: GraphGrant = {
    identity: { tid: "tenant", oid }, clientId: "app", lineage: "first", generation: 1,
    revision: 1, rev: "current", policyVersion: "v1", rights: all.map(c => c.right),
    recheck() {},
    async dispatch(_id, prepare) {
      const start = prepare("synthetic");
      this.recheck();
      const result = await start();
      this.recheck();
      return result;
    },
  };
  const responses: (() => Response)[] = [
    () => Response.json({ value: [{ id: drive, name: "OneDrive", driveType, owner: { user: { id: oid } } }] }),
    () => Response.json({ value: [listed] }),
  ];
  t.mock.method(globalThis, "fetch", async (req: Request) => {
    calls.push(req);
    return responses.shift()?.() ?? new Response(null, { status: 500 });
  });
  const driveId = (await reader.read(grant, listDrives.operation.op, {})).items[0]?.id;
  const driveItemId = (await reader.read(grant, rootChildren.operation.op, { driveId })).items[0]?.id;
  const around = (read: () => Response, after: Record<string, unknown> = meta, before: Record<string, unknown> = meta) =>
    responses.splice(0, responses.length,
      () => Response.json(before), () => Response.json({ id: session, persistChanges: false }, { status: 201 }), read,
      () => new Response(null, { status: 204 }), () => Response.json(after));
  return { reader, grant, calls, saved, around, responses, refs: { driveId, driveItemId } };
}

test("a listed business .xlsx is read inside one unsaved session bound to the same checked file", async t => {
  const { reader, grant, calls, saved, around, refs } = await fixture(t);
  assert.notEqual(refs.driveId, drive);
  assert.notEqual(refs.driveItemId, book);
  const rows = [[listWorksheets, "worksheets?%24select=id%2Cname%2Cposition%2Cvisibility", sheet],
    [listTables, "tables?%24select=id%2Cname%2CshowHeaders%2CshowTotals%2Cstyle", table],
    [listNames, "names?%24select=name%2Ctype%2Cscope%2Cvisible", name]] as const;
  for (const [read, tail, row] of rows) {
    const from = calls.length;
    around(() => Response.json({ value: [row] }));
    const result = await reader.read(grant, read.operation.op, refs);
    assert.equal(result.complete, true);
    assert.equal("cursor" in result, false);
    assert.equal(result.items.length, 1);
    assert.equal(result.items[0]?.name, row.name);
    assert.doesNotMatch(JSON.stringify(result), /odata|legacyId|\$A\$1|private note|FC034FA8|"99"|opaque|c:\{1\}|01ROOT/);
    assert.deepEqual(calls.slice(from).map(req => [req.method, req.url, req.headers.get("Workbook-Session-Id")]), [
      ["GET", check, null], ["POST", origin + item + "/workbook/createSession", null],
      ["GET", origin + item + "/workbook/" + tail + "&%24top=5", session],
      ["POST", origin + item + "/workbook/closeSession", session], ["GET", check, null],
    ]);
    assert.equal(await calls[from + 1]?.text(), "{\"persistChanges\":false}");
    assert.equal(await calls[from + 3]?.text(), "");
  }
  assert.ok(calls.every(req => !req.headers.has("Prefer") && req.redirect === "manual"));
  assert.doesNotMatch([...saved.values()].join(), /opaque|c:\{1\}|Budget\.xlsx|01ROOT/);
});

test("a personal drive, another file type, raw IDs, a foreign reference or a missing right never open a session", async t => {
  const cases = [["personal", file], ["business", { ...file, name: "Budget.xlsm" }], ["business", { ...file, name: "Budget.csv",
    file: { mimeType: "text/csv" } }]] as const;
  for (const [type, listed] of cases) {
    await t.test(type + " " + listed.name, async t => {
      const { reader, grant, calls, refs } = await fixture(t, type, listed);
      for (const read of lists) await assert.rejects(reader.read(grant, read.operation.op, refs), { code: "invalid_arguments" });
      for (const [index, read] of calculations.entries()) {
        const values = Object.fromEntries(numericFunctions[names[index]!]!.map(key => [key, 1]));
        await assert.rejects(reader.read(grant, read.operation.op, { ...refs, ...values }), { code: "invalid_arguments" });
      }
      assert.equal(calls.length, 2);
    });
  }
  const { reader, grant, calls, refs } = await fixture(t);
  const op = listWorksheets.operation.op;
  for (const bad of [args, { ...refs, driveId: drive }, { ...refs, driveItemId: book }, { ...refs, driveItemId: refs.driveId },
    { ...refs, driveId: refs.driveItemId }, { driveItemId: refs.driveItemId }, { ...refs, sessionId: session }]) {
    await assert.rejects(reader.read(grant, op, bad), { code: "invalid_arguments" }, JSON.stringify(bad));
  }
  const files = { ...grant, rights: [listDrives.right, rootChildren.right] };
  await assert.rejects(reader.read(files, op, refs), { code: "unavailable" });
  await assert.rejects(reader.read({ ...grant, rights: [listWorksheets.right] }, op, refs), { code: "unavailable" });
  await assert.rejects(reader.read({ ...grant, rights: [listWorksheets.right] }, listTables.operation.op, refs), { code: "unavailable" });
  await assert.rejects(reader.read(grant, op, refs, "x".repeat(43)), { code: "invalid_cursor" });
  assert.equal(calls.length, 2);
});

test("more rows than one page, a changed file, a malformed worksheet ID or a throttled read return nothing", async t => {
  const { reader, grant, calls, around, refs } = await fixture(t);
  const run = () => reader.read(grant, listWorksheets.operation.op, refs);
  const close = origin + item + "/workbook/closeSession";
  for (const read of [
    () => Response.json({ value: [sheet], "@odata.nextLink": origin + item + "/workbook/worksheets?$skip=5" }),
    () => Response.json({ value: [{ ...sheet, id: "Sheet1" }] }),
    () => Response.json({ value: [{ ...sheet, name: session }] }),
  ]) {
    const from = calls.length;
    around(read);
    await assert.rejects(run(), { code: "provider_error" });
    assert.equal(calls.slice(from).filter(req => req.url.includes("/workbook/worksheets")).length, 1);
    assert.equal(calls.slice(from).filter(req => req.url === close).length, 1);
    assert.equal(calls.slice(from).filter(req => req.url.endsWith("/createSession")).length, 1);
  }
  for (const patch of [{ eTag: "\"{1},2\"" }, { cTag: "\"c:{1},2\"" }, { cTag: undefined }, { name: "Renamed.xlsx" },
    { parentReference: { driveId: drive, id: "01OTHER" } }, { parentReference: { driveId: "b!other", id: "01ROOT" } }]) {
    const from = calls.length;
    around(() => Response.json({ value: [sheet] }), { ...meta, ...patch });
    await assert.rejects(run(), { code: "provider_error" });
    assert.equal(calls.length, from + 5);
  }
  const from = calls.length;
  around(() => new Response(null, { status: 429, headers: { "Retry-After": "1" } }));
  const failure = await run().then(() => undefined, (error: unknown) => error as { code?: string });
  assert.equal(failure?.code, "throttled");
  // A throttled read is never retried inside the session and returns no rows.
  assert.deepEqual(calls.slice(from, from + 3).map(req => req.url.split("/workbook/")[1]?.split("?")[0] ?? "item"),
    ["item", "createSession", "worksheets"]);
  assert.equal(calls.slice(from).filter(req => req.url.includes("/workbook/worksheets")).length, 1);
  const sent = calls.length;
  await assert.rejects(run(), { code: "throttled" });
  assert.equal(calls.length, sent);
});

test("every calculator posts only its numbers inside one unsaved session on the checked file and returns one number", async t => {
  const { reader, grant, calls, saved, around, refs } = await fixture(t);
  for (const [index, read] of calculations.entries()) {
    const name = names[index]!;
    const values = Object.fromEntries(numericFunctions[name]!.map((key, position) => [key, position - 3.5]));
    const from = calls.length;
    around(() => Response.json({ "@odata.context": origin + "/v1.0/$metadata#workbookFunctionResult",
      "@odata.type": "#microsoft.graph.workbookFunctionResult",
      "@odata.id": "/users('" + oid + "')/drive/root/workbook/functions/" + name + "()", error: null, value: index + 0.25 }));
    const result = await reader.read(grant, read.operation.op, { ...refs, ...values });
    assert.deepEqual(result, { complete: true, items: [{ value: index + 0.25, error: null }] }, name);
    assert.doesNotMatch(JSON.stringify(result), /odata|users|functions/);
    assert.deepEqual(calls.slice(from).map(req => [req.method, req.url, req.headers.get("Workbook-Session-Id")]), [
      ["GET", check, null], ["POST", origin + item + "/workbook/createSession", null],
      ["POST", origin + item + "/workbook/functions/" + name, session],
      ["POST", origin + item + "/workbook/closeSession", session], ["GET", check, null],
    ]);
    assert.equal(await calls[from + 1]?.text(), "{\"persistChanges\":false}");
    assert.equal(await calls[from + 2]?.text(), JSON.stringify(values));
    assert.equal(await calls[from + 3]?.text(), "");
  }
  assert.equal(calls.length, 2 + 116 * 5);
  assert.ok(calls.every(req => !req.headers.has("Prefer") && req.redirect === "manual"));
  assert.doesNotMatch([...saved.values()].join(), /opaque|c:\{1\}|Budget\.xlsx|01ROOT/);
});

test("a calculator needs its own right, a listed business .xlsx and typed references before any session opens", async t => {
  const abs = calculations[names.indexOf("abs")]!;
  const cos = calculations[names.indexOf("cos")]!;
  const cases = [["personal", file], ["business", { ...file, name: "Budget.xlsm" }], ["business", { ...file, name: "Budget.csv",
    file: { mimeType: "text/csv" } }]] as const;
  for (const [type, listed] of cases) {
    await t.test(type + " " + listed.name, async t => {
      const { reader, grant, calls, refs } = await fixture(t, type, listed);
      await assert.rejects(reader.read(grant, abs.operation.op, { ...refs, number: 1 }), { code: "invalid_arguments" });
      assert.equal(calls.length, 2);
    });
  }
  const { reader, grant, calls, refs } = await fixture(t);
  const op = abs.operation.op;
  for (const bad of [{ ...args, number: 1 }, { ...refs, driveItemId: book, number: 1 }, { ...refs, driveId: drive, number: 1 },
    { ...refs, driveItemId: refs.driveId, number: 1 }, { ...refs }, { ...refs, number: "1" }, { ...refs, number: "=A1" },
    { ...refs, number: 1, address: "A1" }, { ...refs, number: 1, sessionId: session }, { ...refs, number: 1e308 }]) {
    await assert.rejects(reader.read(grant, op, bad), { code: "invalid_arguments" }, JSON.stringify(bad));
  }
  const files = [listDrives.right, rootChildren.right];
  for (const rights of [files, [...files, ...reads.slice(0, 3).map(read => read.right)], [...files, cos.right], [abs.right]]) {
    await assert.rejects(reader.read({ ...grant, rights }, op, { ...refs, number: 1 }), { code: "unavailable" });
  }
  await assert.rejects(reader.read(grant, op, { ...refs, number: 1 }, "x".repeat(43)), { code: "invalid_cursor" });
  assert.equal(calls.length, 2);
});

test("a failed, oversized, continued, changed or throttled calculation returns no provider text and is never retried", async t => {
  const { reader, grant, calls, around, refs } = await fixture(t);
  const op = calculations[names.indexOf("abs")]!.operation.op;
  const run = () => reader.read(grant, op, { ...refs, number: -1 });
  const sent = (from: number, tail: string) => calls.slice(from).filter(req => req.url === origin + item + "/workbook/" + tail).length;
  around(() => Response.json({ value: null, error: "#NUM! in Sheet1!$A$1" }));
  assert.deepEqual(await run(), { complete: true, items: [{ value: null, error: "calculation_failed" }] });
  let from = calls.length;
  around(() => Response.json({ value: 1, error: null, "@odata.context": "x".repeat(4096) }));
  await assert.rejects(run(), { code: "too_large" });
  assert.deepEqual([sent(from, "createSession"), sent(from, "functions/abs"), sent(from, "closeSession")], [1, 1, 1]);
  for (const fields of [{ "@odata.nextLink": origin + item + "/workbook/functions/abs?$skip=1" }, { value: "=1+1" }, { value: true },
    { value: [[1]] }, { value: null }, { error: "failed" }, { error: {} }, { address: "Sheet1!A1" }, { formulas: [["=1"]] },
    { "@odata.type": "#microsoft.graph.workbookRange" }, { "@odata.type": null }, { "@odata.id": "" }, { "@odata.id": 7 },
    { "@odata.id": "/workbook/functions/abs()\n" }, { "@odata.id": "x".repeat(2049) }, { "@odata.etag": "W/\"1\"" }]) {
    from = calls.length;
    around(() => Response.json({ value: 1, error: null, ...fields }));
    await assert.rejects(run(), { code: "provider_error" }, JSON.stringify(fields));
    assert.deepEqual([sent(from, "createSession"), sent(from, "functions/abs"), sent(from, "closeSession")], [1, 1, 1]);
  }
  for (const patch of [{ eTag: "\"{1},2\"" }, { cTag: "\"c:{1},2\"" }, { name: "Renamed.xlsx" }]) {
    from = calls.length;
    around(() => Response.json({ value: 1, error: null }), { ...meta, ...patch });
    await assert.rejects(run(), { code: "provider_error" });
    assert.equal(calls.length, from + 5);
  }
  from = calls.length;
  around(() => new Response(null, { status: 429, headers: { "Retry-After": "1" } }));
  await assert.rejects(run(), { code: "throttled" });
  assert.equal(sent(from, "functions/abs"), 1);
  const quiet = calls.length;
  await assert.rejects(run(), { code: "throttled" });
  assert.equal(calls.length, quiet);
});
// Sheet, table and range reads. Each route is its op suffix, slot, path tail, documentation page, consent group and $select.
const sheetSlot: Slot = ["worksheetId", "excel.worksheet", "excel.worksheets.list", "bracedGuid"];
const tableSlot: Slot = ["tableId", "excel.table", "excel.tables.list", "id"];
const at = "/range(address='{address}')";
const gridKeys = "address,rowCount,columnCount,cellCount,rowIndex,columnIndex,values,text,formulas,numberFormat";
const routes = [
  ["worksheet.get", sheetSlot, "", "worksheet-get", "excel.workbook", "id,name,position,visibility"],
  ["worksheet.tables.list", sheetSlot, "/tables", "worksheet-list-tables", "excel.workbook", "name,showHeaders,showTotals,style"],
  ["worksheet.charts.list", sheetSlot, "/charts", "worksheet-list-charts", "excel.workbook", "name,height,width,left,top"],
  ["worksheet.pivotTables.list", sheetSlot, "/pivotTables", "workbookworksheet-list-pivottables", "excel.workbook", "name"],
  ["worksheet.protection.get", sheetSlot, "/protection", "worksheetprotection-get", "excel.workbook", "protected"],
  ["worksheet.usedRange.get", sheetSlot, "/usedRange", "worksheet-usedrange", "excel.ranges", ""],
  ["worksheet.range.get", sheetSlot, at, "range-get", "excel.ranges", gridKeys],
  ["range.format.get", sheetSlot, at + "/format", "rangeformat-get", "excel.ranges",
    "columnWidth,rowHeight,horizontalAlignment,verticalAlignment,wrapText"],
  ["range.font.get", sheetSlot, at + "/format/font", "rangefont-get", "excel.ranges", "bold,color,italic,name,size,underline"],
  ["range.fill.get", sheetSlot, at + "/format/fill", "rangefill-get", "excel.ranges", "color"],
  ["range.borders.list", sheetSlot, at + "/format/borders", "rangeborder-list", "excel.ranges", "sideIndex,color,style,weight"],
  ["table.get", tableSlot, "", "table-get", "excel.workbook", "id,name,showHeaders,showTotals,style"],
  ["table.columns.list", tableSlot, "/columns", "table-list-columns", "excel.workbook", "index,name"],
  ["table.rows.list", tableSlot, "/rows", "table-list-rows", "excel.tables", "index,values"],
  ["table.range.get", tableSlot, "/range", "table-range", "excel.tables", ""],
  ["table.headerRowRange.get", tableSlot, "/headerRowRange", "table-headerrowrange", "excel.tables", ""],
  ["table.dataBodyRange.get", tableSlot, "/dataBodyRange", "table-databodyrange", "excel.tables", ""],
  ["table.totalRowRange.get", tableSlot, "/totalRowRange", "table-totalrowrange", "excel.tables", ""],
  ["table.sort.get", tableSlot, "/sort", "tablesort-get", "excel.workbook", "matchCase,method"],
] as const;
const route = (suffix: (typeof routes)[number][0]) => routes.findIndex(([name]) => name === suffix);
const listed = (i: number) => routes[i]![0].endsWith(".list");
const addressed = (i: number) => routes[i]![2].startsWith(at);
const gridded = (i: number) => /[rR]ange\.get$/.test(routes[i]![0]);
const onSheet = (i: number) => routes[i]![1] === sheetSlot;
const encoded = "%7BFC034FA8-F8CC-4D24-9C0A-02A81B7792A0%7D";

function wire(i: number, address = "A1:B2", top = 5) {
  const [, , tail, , , select] = routes[i]!;
  const query = [...(select ? ["%24select=" + select.replaceAll(",", "%2C")] : []), ...(listed(i) ? ["%24top=" + top] : [])];
  return origin + item + "/workbook/" + (onSheet(i) ? "worksheets/" + encoded : "tables/99") + tail.replace("{address}", address) +
    (query.length ? "?" + query.join("&") : "");
}
function raw(i: number, patch: Record<string, unknown> = {}): Record<string, unknown> {
  return { ...args, ...(onSheet(i) ? { worksheetId: sheetId } : { tableId: "99" }), ...(addressed(i) ? { address: "A1:B2" } : {}), ...patch };
}
const without = (value: Record<string, unknown>, key: string) => Object.fromEntries(Object.entries(value).filter(([name]) => name !== key));

function cellsAt(address: string, rowIndex: number, columnIndex: number, rowCount: number, columnCount: number) {
  const fill = <T>(value: T) => Array.from({ length: rowCount }, () => Array.from({ length: columnCount }, () => value));
  return { address, rowIndex, columnIndex, rowCount, columnCount, cellCount: rowCount * columnCount,
    values: fill(1), text: fill("1"), formulas: fill("=A1"), numberFormat: fill("General") };
}
const cells = {
  address: "Sheet1!A1:B2", rowIndex: 0, columnIndex: 0, rowCount: 2, columnCount: 2, cellCount: 4,
  values: [[1, true], ["a", null]], text: [["1", "TRUE"], ["a", ""]], formulas: [["=A2+1", true], ["a", null]],
  numberFormat: [["General", "General"], ["0.00", "General"]],
};
const range = {
  ...cells, "@odata.type": "#microsoft.graph.workbookRange", "@odata.id": "/workbook/worksheets(%27%7BFC034FA8%7D%27)/range()",
  addressLocal: "Sheet1!A1:B2", formulasLocal: cells.formulas, formulasR1C1: [["=R[1]C+1", true], ["a", null]],
  valueTypes: [["Double", "Boolean"], ["String", "Empty"]], hidden: false,
};
const shown = { name: "Table1", showHeaders: true, showTotals: false, style: "TableStyleMedium2" };
const format = { columnWidth: 64, rowHeight: null, horizontalAlignment: "General", verticalAlignment: "Bottom", wrapText: null };
const font = { bold: true, color: "#000000", italic: false, name: "Calibri", size: 11, underline: "None" };
const border = { sideIndex: "EdgeTop", color: "#000000", style: "Continuous", weight: "Thin" };
const chart = { name: "Chart 1", height: 200, width: 300.5, left: 10, top: 20 };
const row = { index: 0, values: [["East", 12.5, true, null]] };
// What the service returns, what is selected from it, and one wrongly typed value that must fail the whole read.
type Row = Record<string, unknown>;
const samples: readonly (readonly [given: Row, selected: Row, wrong: Row])[] = [
  [sheet, { id: sheetId, name: "Sheet1", position: 0, visibility: "Visible" }, { position: "0" }],
  [table, shown, { showTotals: "no" }],
  [{ id: "{C1}", ...chart }, chart, { height: "200" }],
  [{ id: "{P1}", name: "PivotTable1" }, { name: "PivotTable1" }, { name: 7 }],
  [{ protected: true, options: { allowSort: true } }, { protected: true }, { protected: "yes" }],
  [range, cells, { values: "x" }],
  [range, cells, { text: [[1, 2], [3, 4]] }],
  [{ ...format, "@odata.id": "/workbook/worksheets(%27%7BFC034FA8%7D%27)/range()/format" }, format, { wrapText: "no" }],
  [{ ...font, "@odata.type": "#microsoft.graph.workbookRangeFont" }, font, { size: "11" }],
  [{ color: "#FFFF00", "@odata.type": "#microsoft.graph.workbookRangeFill" }, { color: "#FFFF00" }, { color: 7 }],
  [{ id: "EdgeTop", ...border }, border, { sideIndex: null }],
  [table, { id: "99", ...shown }, { style: 7 }],
  [{ id: "1", index: 0, name: "Region", values: [["Region"], ["East"]] }, { index: 0, name: "Region" }, { index: "0" }],
  [{ id: "0", ...row }, row, { values: [[{}]] }],
  [range, cells, { formulas: null }],
  [range, cells, { numberFormat: [["General"]] }],
  [range, cells, { cellCount: "4" }],
  [range, cells, { address: 7 }],
  [{ matchCase: false, method: "PinYin", fields: [{ key: 0, ascending: true }] }, { matchCase: false, method: "PinYin" },
    { matchCase: "no" }],
];
const reply = (i: number, given: unknown) => () => Response.json(listed(i) ? { value: [given] } : given);
const files = ["files.drive.root.children.list", "files.drive.item.children.list"];

test("19 sheet, table and range reads follow the lists in the registered set, each a documented v1.0 GET that discloses Files.ReadWrite", () => {
  assert.equal(selections.length, 19);
  assert.equal(Object.isFrozen(selections), true);
  assert.deepEqual(selections.map(read => read.operation.op), routes.map(([suffix]) => "excel." + suffix));
  assert.deepEqual(reads.slice(3, 22), selections);
  assert.equal(trustedReads([...lists, ...selections]).length, 22);
  for (const [i, read] of selections.entries()) {
    const [suffix, slot, tail, documentation, topic, select] = routes[i]!;
    const { transport, operation, right } = read;
    const description = right.description;
    const base = "/workbook/" + (onSheet(i) ? "worksheets" : "tables");
    assert.deepEqual([transport.method, transport.version, transport.target, transport.effect, transport.paging, transport.scope],
      ["GET", "v1.0", "me", "read", listed(i) ? "page" : "single", "Files.ReadWrite"], suffix);
    assert.equal(transport.path, "/me/drive/items/{driveItem-id}" + base + "/{id|name}" + tail);
    assert.equal(transport.documentation, documentation);
    assert.equal(transport.operationId,
      "v1.0:api/" + documentation + ".md#GET /me/drive/items/{}" + base + "/{}" + tail.replace("{address}", "<address>"));
    assert.equal(operation.topic, topic);
    assert.deepEqual(right.scopes, ["Files.ReadWrite"]);
    assert.deepEqual(right.requiresAny, [["files.drives.list"], files, [slot[2]]]);
    assert.match(description, /work or school OneDrive/);
    assert.match(description, /Files\.ReadWrite, a permission that can also change your files/);
    assert.match(description, /temporary session that never saves\. It is closed afterwards or left to expire\./);
    assert.equal(/at most 100 rows, 100 columns and 2,500 cells/.test(description), gridded(i), suffix);
    assert.equal(/does not fit in a single result/.test(description), gridded(i) || suffix === "table.rows.list", suffix);
    assert.equal(/formulas as stored text/.test(description), gridded(i), suffix);
    assert.equal(/plain A1 address such as A1:B2 that only selects cells and is never evaluated as a formula/.test(description),
      addressed(i), suffix);
    for (const text of Object.values(operation.label)) assert.ok(text.length > 0 && text.length < 40, text);
    assert.deepEqual(operation.args.required, ["driveId", "driveItemId", slot[0], ...(addressed(i) ? ["address"] : [])]);
    assert.equal(operation.args.additionalProperties, false);
    assert.equal(operation.js.includes("limit?:number"), listed(i), suffix);
    assert.doesNotMatch(operation.js, /cursor|session/i);
    const bound = pinned(read, { [slot[0]]: slot[3], ...(addressed(i) ? { address: "a1" } : {}) }, slot);
    assert.equal(bound.skipSelect, select ? undefined : true, suffix);
    assert.deepEqual([bound.produces, bound.body, bound.skipTop], [undefined, undefined, undefined], suffix);
    assert.deepEqual(Object.keys(JSON.parse(transport.projection)), (select || gridKeys).split(","), suffix);
  }
  assert.equal(selections[route("range.font.get")]!.transport.operationId,
    "v1.0:api/rangefont-get.md#GET /me/drive/items/{}/workbook/worksheets/{}/range(address='<address>')/format/font");
  assert.equal(selections[route("table.rows.list")]!.transport.operationId,
    "v1.0:api/table-list-rows.md#GET /me/drive/items/{}/workbook/tables/{}/rows");
  assert.match(selections[route("table.rows.list")]!.right.description, /at most 10 rows of up to 100 columns and cannot continue/);
  assert.equal(new Set([...lists, ...selections].flatMap(read => Object.values(read.operation.label))).size, 66);
  assert.equal(new Set([...lists, ...selections].map(read => read.right.limits)).size, 22);
  assert.equal(new Set(selections.map(read => read.right.id)).size, 19);
});

const badSheets = ["Sheet1", "FC034FA8-F8CC-4D24-9C0A-02A81B7792A0", sheetId + "/range", "{FC034FA8}", "", 7, null];
const badTables = ["99/rows", "99?$expand=rows", "Table 1", "'99'", "99)", "", 7, null];
const goodCells = ["A1", "XFD1048576", "A1:AX50", "A1:A100", "A1:CV1", "C3:D4", "XFC1048575:XFD1048576"];
const badCells = ["a1", "Sheet1!A1", "A1')/delete", "$A$1", "A0", "A01", "A1:A101", "A1:CW1", "B2:A1", "A1:AX51", "XFE1", "A1048577",
  "AAAA1", "A1:ZZ1", "R1C1", "=1", "=SUM(A1)", "A:A", "1:1", "A1:B2:C3", "A1,B2", "A1 B2", "A1:", "", " A1", "A1\n", 7, null, ["A1"]];

test("each sheet, table or range read plans one GET for one listed sheet or table and one bounded plain address", () => {
  for (const [i, read] of selections.entries()) {
    const [suffix, slot] = routes[i]!;
    const step = read.plan(raw(i));
    assert.equal(step.url.href, wire(i), suffix);
    assert.deepEqual([step.method, step.single, step.body], ["GET", !listed(i), undefined], suffix);
    assert.doesNotMatch(step.url.href, /drives|root:|users|b!|session/i);
    if (listed(i)) assert.equal(read.plan(raw(i, { limit: 10 })).url.href, wire(i, "A1:B2", 10));
    const other = onSheet(i) ? { tableId: "99" } : { worksheetId: sheetId };
    for (const bad of [
      ...(listed(i) ? [0, 11, 1.5, "5"] : [1]).map(limit => raw(i, { limit })),
      without(raw(i), slot[0]), { ...without(raw(i), slot[0]), ...other }, raw(i, other), without(raw(i), "driveId"),
      without(raw(i), "driveItemId"), raw(i, { driveItemId: "root:/Book.xlsx:" }), raw(i, { driveItemId: book + "/workbook" }),
      ...["formula", "formulas", "values", "sessionId", "cursor", "persistChanges", "filter", "name", "path"].map(key => raw(i, { [key]: "x" })),
      addressed(i) ? without(raw(i), "address") : raw(i, { address: "A1" }),
      ...(onSheet(i) ? badSheets : badTables).map(value => raw(i, { [slot[0]]: value })),
      ...(addressed(i) ? badCells.map(address => raw(i, { address })) : []),
    ]) assert.throws(() => read.plan(bad), { message: "invalid_arguments" }, suffix + " " + JSON.stringify(bad));
    if (addressed(i)) for (const address of goodCells) assert.equal(read.plan(raw(i, { address })).url.href, wire(i, address));
  }
});

test("projections keep the selected sheet, table, range and format fields and refuse a wrong type or another item", () => {
  for (const [i, read] of selections.entries()) {
    const [given, selected, wrong] = samples[i]!;
    assert.deepEqual(read.plan(raw(i)).project(given), selected, routes[i]![0]);
    assert.throws(() => read.plan(raw(i)).project({ ...given, ...wrong }), { message: "provider_error" }, routes[i]![0]);
  }
  for (const id of ["{00000000-F8CC-4D24-9C0A-02A81B7792A0}", "Sheet1", 7]) {
    assert.throws(() => selections[route("worksheet.get")]!.plan(raw(0)).project({ ...sheet, id }), { message: "provider_error" });
  }
  for (const id of ["100", "99/rows", 99]) {
    assert.throws(() => selections[route("table.get")]!.plan(raw(route("table.get"))).project({ ...table, id }),
      { message: "provider_error" });
  }
});

// A sheet and a table reference from the workbook's own lists, as every sheet, table or range read requires.
async function selectors(t: TestContext) {
  const made = await fixture(t);
  const { reader, grant, around, refs } = made;
  around(() => Response.json({ value: [sheet] }));
  const worksheetId = (await reader.read(grant, listWorksheets.operation.op, refs)).items[0]?.id;
  around(() => Response.json({ value: [table] }));
  const tableId = (await reader.read(grant, listTables.operation.op, refs)).items[0]?.id;
  const typed = (i: number, patch: Row = {}): Row =>
    ({ ...refs, ...(onSheet(i) ? { worksheetId } : { tableId }), ...(addressed(i) ? { address: "A1:B2" } : {}), ...patch });
  return { ...made, worksheetId, tableId, typed };
}
const shape = (req: Request) => [req.method, req.url, req.headers.get("Workbook-Session-Id")];
const framed = (read: string) => [
  ["GET", check, null], ["POST", origin + item + "/workbook/createSession", null], ["GET", read, session],
  ["POST", origin + item + "/workbook/closeSession", session], ["GET", check, null],
];

test("every sheet, table or range read runs inside one unsaved session and returns only its selected fields", async t => {
  const { reader, grant, calls, saved, around, worksheetId, tableId, typed } = await selectors(t);
  assert.notEqual(worksheetId, sheetId);
  assert.notEqual(tableId, "99");
  assert.equal(calls.length, 12);
  const held = saved.size;
  for (const [i, read] of selections.entries()) {
    const [suffix, slot] = routes[i]!;
    const [given, selected] = samples[i]!;
    const from: number = calls.length;
    around(reply(i, { "@odata.context": origin + "/v1.0/$metadata#workbook", ...given }));
    const result = await reader.read(grant, read.operation.op, typed(i));
    // A get returns the reference it was asked with in place of the service's ID.
    assert.deepEqual(result, { complete: true, items: ["id" in selected ? { ...selected, id: typed(i)[slot[0]] } : selected] }, suffix);
    assert.doesNotMatch(JSON.stringify(result),
      /odata|opaque|c:\{1\}|01ROOT|FC034FA8|"99"|legacyId|\{C1\}|\{P1\}|EdgeTop",".*EdgeTop|allowSort|ascending|Local|R1C1|valueTypes/, suffix);
    assert.deepEqual(calls.slice(from).map(shape), framed(wire(i)), suffix);
    assert.equal(await calls[from + 1]?.text(), "{\"persistChanges\":false}");
    assert.equal(await calls[from + 3]?.text(), "");
  }
  assert.equal(calls.length, 12 + 19 * 5);
  assert.equal(saved.size, held);
  assert.ok(calls.every(req => !req.headers.has("Prefer") && req.redirect === "manual"));
  assert.doesNotMatch([...saved.values()].join(), /opaque|c:\{1\}|Budget\.xlsx|01ROOT|Sheet1|Table1/);
});

test("a sheet, table or range read needs its own right, the list rights and typed references before any session opens", async t => {
  const { reader, grant, calls, refs, worksheetId, tableId, typed } = await selectors(t);
  const from = calls.length;
  const base = [listDrives.right, rootChildren.right];
  for (const [i, read] of selections.entries()) {
    const [suffix, slot] = routes[i]!;
    const op = read.operation.op;
    const list = onSheet(i) ? listWorksheets.right : listTables.right;
    for (const bad of [
      raw(i), typed(i, { [slot[0]]: onSheet(i) ? sheetId : "99" }), typed(i, { [slot[0]]: onSheet(i) ? "Sheet1" : "Table1" }),
      typed(i, { [slot[0]]: onSheet(i) ? tableId : worksheetId }), typed(i, { [slot[0]]: refs.driveItemId }),
      without(typed(i), slot[0]), typed(i, onSheet(i) ? { tableId } : { worksheetId }), typed(i, { driveItemId: book }),
      typed(i, { driveId: drive }), typed(i, { driveItemId: refs.driveId }), typed(i, { sessionId: session }),
      typed(i, { formula: "=1+1" }), typed(i, { values: [[1]] }), ...(listed(i) ? [typed(i, { limit: 11 })] : [typed(i, { limit: 1 })]),
      ...(addressed(i) ? ["Sheet1!A1", "=SUM(A1)", "A1:A101", "a1", undefined].map(address => typed(i, { address }))
        : [typed(i, { address: "A1" })]),
    ]) await assert.rejects(reader.read(grant, op, bad), { code: "invalid_arguments" }, suffix + " " + JSON.stringify(bad));
    for (const rights of [[...base, list], [read.right], [...base, read.right], [list, read.right]]) {
      await assert.rejects(reader.read({ ...grant, rights }, op, typed(i)), { code: "unavailable" }, suffix);
    }
    await assert.rejects(reader.read(grant, op, typed(i), "x".repeat(43)), { code: "invalid_cursor" }, suffix);
  }
  assert.equal(calls.length, from);
});

test("a sheet or table reference from an earlier file version or past its expiry is refused until the list is read again", async t => {
  const { reader, grant, calls, saved, around, responses, refs, worksheetId, tableId, typed } = await selectors(t);
  const sheetGet = route("worksheet.get");
  const tableGet = route("table.get");
  const read = (i: number, patch: Row = {}) => reader.read(grant, selections[i]!.operation.op, typed(i, patch));
  const changed = { ...meta, eTag: "\"{1},2\"", cTag: "\"c:{1},2\"" };
  // The file changed after it was listed. The check before the session refuses it and nothing else is sent.
  let from = calls.length;
  around(reply(sheetGet, sheet), changed, changed);
  await assert.rejects(read(sheetGet), { code: "provider_error" });
  assert.equal(calls.length, from + 1);
  // Listing the folder again names the new version. References listed from the old version do not carry over to it.
  responses.splice(0, responses.length, () => Response.json({ value: [{ ...file, eTag: changed.eTag }] }));
  const driveItemId = (await reader.read(grant, rootChildren.operation.op, { driveId: refs.driveId })).items[0]?.id;
  assert.notEqual(driveItemId, refs.driveItemId);
  from = calls.length;
  await assert.rejects(read(sheetGet, { driveItemId }), { code: "invalid_arguments" });
  await assert.rejects(read(tableGet, { driveItemId }), { code: "invalid_arguments" });
  await assert.rejects(read(route("worksheet.range.get"), { driveItemId }), { code: "invalid_arguments" });
  await assert.rejects(read(route("table.rows.list"), { driveItemId }), { code: "invalid_arguments" });
  assert.equal(calls.length, from);
  // Listing the sheets of the new version issues a reference that works for it.
  const relist = async () => {
    around(() => Response.json({ value: [sheet] }), changed, changed);
    return (await reader.read(grant, listWorksheets.operation.op, { driveId: refs.driveId, driveItemId })).items[0]?.id;
  };
  const renewed = await relist();
  assert.notEqual(renewed, worksheetId);
  around(reply(sheetGet, sheet), changed, changed);
  assert.deepEqual((await read(sheetGet, { driveItemId, worksheetId: renewed })).items,
    [{ id: renewed, name: "Sheet1", position: 0, visibility: "Visible" }]);
  from = calls.length;
  await assert.rejects(read(tableGet, { driveItemId, tableId }), { code: "invalid_arguments" });
  assert.equal(calls.length, from);
  // The same reference stops working once its saved record has expired, and a fresh list recovers.
  const mine = [...saved].filter(([, value]) => JSON.parse(value).kind === "excel.worksheet");
  assert.equal(mine.length, 2);
  for (const [key, value] of mine) saved.set(key, JSON.stringify({ ...JSON.parse(value), expiresAt: Date.now() - 1 }));
  from = calls.length;
  await assert.rejects(read(sheetGet, { driveItemId, worksheetId: renewed }), { code: "invalid_arguments" });
  await assert.rejects(read(route("worksheet.usedRange.get"), { driveItemId, worksheetId: renewed }), { code: "invalid_arguments" });
  assert.equal(calls.length, from);
  const again = await relist();
  assert.notEqual(again, renewed);
  around(reply(route("worksheet.usedRange.get"), range), changed, changed);
  assert.deepEqual((await read(route("worksheet.usedRange.get"), { driveItemId, worksheetId: again })).items, [cells]);
});

test("a range, row or list reply that differs from what was asked, is too large, continues or follows a change returns nothing", async t => {
  const { reader, grant, calls, around, typed } = await selectors(t);
  const close = origin + item + "/workbook/closeSession";
  // Every refusal still closes the session once, and nothing is retried. A reply that continues stops before the file recheck.
  async function refuse(i: number, body: unknown, code: string, patch: Row = {}, after: Row = meta, count = 5) {
    const from = calls.length;
    around(() => Response.json(body), after);
    await assert.rejects(reader.read(grant, selections[i]!.operation.op, typed(i, patch)), { code }, JSON.stringify(body).slice(0, 200));
    assert.equal(calls.length, from + count, JSON.stringify(body).slice(0, 200));
    assert.equal(calls[from + 3]?.url, close);
  }
  async function accept(i: number, body: unknown, patch: Row = {}) {
    around(() => Response.json(body));
    return (await reader.read(grant, selections[i]!.operation.op, typed(i, patch))).items;
  }
  const asked = route("worksheet.range.get");
  for (const patch of [{ cellCount: 5 }, { address: "Sheet1!A2:B3" }, { address: "Sheet1!A1:B3" }, { address: "Sheet1!A1" },
    { columnIndex: 1 }, { rowIndex: 1 }, { rowCount: 3 }, { columnCount: 1 }, { formulas: [[]] }, { values: [[1, 2]] },
    { values: [[{}, 3], [true, null]] }, { values: [[[1], 3], [true, null]] }, { text: [[1, 2], [3, 4]] }, { numberFormat: null },
    { address: 7 }, { address: "Sheet1!A1:B2:C3" }, { address: "x".repeat(257) },
  ]) await refuse(asked, { ...range, ...patch }, "provider_error");
  await refuse(asked, { ...range, "@odata.nextLink": origin + item + "/workbook?$skip=1" }, "provider_error", {}, meta, 4);
  await refuse(asked, cellsAt("Sheet1!A1:A101", 0, 0, 101, 1), "too_large");
  assert.deepEqual(await accept(asked, { ...range, address: "'Q1 Plan'!A1:B2" }), [{ ...cells, address: "'Q1 Plan'!A1:B2" }]);
  assert.deepEqual(await accept(asked, cellsAt("Sheet1!A1", 0, 0, 1, 1), { address: "A1" }), [cellsAt("Sheet1!A1", 0, 0, 1, 1)]);
  assert.deepEqual(await accept(asked, cellsAt("Sheet1!A1:T20", 0, 0, 20, 20), { address: "A1:T20" }),
    [cellsAt("Sheet1!A1:T20", 0, 0, 20, 20)]);
  // A range within the cell limits can still hold more content than one result carries.
  await refuse(asked, cellsAt("Sheet1!A1:AX50", 0, 0, 50, 50), "too_large", { address: "A1:AX50" });
  // A range without an address is bounded by the reply alone.
  for (const suffix of ["worksheet.usedRange.get", "table.range.get", "table.headerRowRange.get", "table.dataBodyRange.get",
    "table.totalRowRange.get"] as const) {
    const i = route(suffix);
    const used = cellsAt("Sheet1!C3:E4", 2, 2, 2, 3);
    assert.deepEqual(await accept(i, { ...used, valueTypes: used.values }), [used], suffix);
    for (const patch of [{ rowIndex: 0 }, { columnCount: 2 }, { cellCount: 5 }, { text: [["1", "1", "1"]] }, { address: "Sheet1" }]) {
      await refuse(i, { ...used, ...patch }, "provider_error");
    }
    await refuse(i, cellsAt("Sheet1!A1:A101", 0, 0, 101, 1), "too_large");
    await refuse(i, cellsAt("Sheet1!A1:CW1", 0, 0, 1, 101), "too_large");
    await refuse(i, cellsAt("Sheet1!A1:AY50", 0, 0, 50, 51), "too_large");
  }
  const rows = route("table.rows.list");
  assert.deepEqual(await accept(rows, { value: [row, { index: 1, values: [["West", 3, false, ""]] }] }),
    [row, { index: 1, values: [["West", 3, false, ""]] }]);
  const six = Array.from({ length: 6 }, (_, index) => ({ index, values: [[index]] }));
  for (const value of [[{ index: 0, values: [["East"], ["West"]] }], [{ index: 0, values: [[]] }], [{ index: 0, values: [] }],
    [{ index: -1, values: [[1]] }], [{ index: 1.5, values: [[1]] }], [{ index: 0, values: [[{ formula: "=1" }]] }], [{ values: [[1]] }], six,
  ]) await refuse(rows, { value }, "provider_error");
  await refuse(rows, { value: [{ index: 0, values: [Array.from({ length: 101 }, () => 1)] }] }, "too_large");
  for (const suffix of ["table.rows.list", "range.borders.list", "worksheet.charts.list", "table.columns.list"] as const) {
    const i = route(suffix);
    await refuse(i, { value: [samples[i]![0]], "@odata.nextLink": origin + item + "/workbook?$skip=5" }, "provider_error", {}, meta, 4);
  }
  for (const patch of [{ eTag: "\"{1},2\"" }, { cTag: "\"c:{1},2\"" }, { name: "Renamed.xlsx" }]) {
    await refuse(asked, range, "provider_error", {}, { ...meta, ...patch });
  }
  const from = calls.length;
  around(() => new Response(null, { status: 429, headers: { "Retry-After": "1" } }));
  await assert.rejects(reader.read(grant, selections[asked]!.operation.op, typed(asked)), { code: "throttled" });
  assert.equal(calls.slice(from).filter(req => req.url.includes("/range(address=")).length, 1);
  const quiet = calls.length;
  await assert.rejects(reader.read(grant, selections[asked]!.operation.op, typed(asked)), { code: "throttled" });
  assert.equal(calls.length, quiet);
});

test("only the worksheet list accepts the exact root filename lookup as its file source", () => {
  const named = rootByName.operation.op;
  const accepting = [...reads, ...selections].filter(read =>
    Object.values(JSON.parse(read.transport.preconditions).consumes as Record<string, { from: string[] }>)
      .some(source => source.from.includes(named)) || (read.right.requiresAny ?? []).flat().includes(named));
  assert.deepEqual(accepting, [listWorksheets]);
  assert.equal(listWorksheets.right.revision, "2");
  assert.deepEqual(listWorksheets.right.requiresAny, [[listDrives.operation.op], [...listings, named]]);
  assert.deepEqual(listWorksheets.right.scopes, ["Files.ReadWrite"]);
  for (const read of [listTables, listNames]) assert.deepEqual(read.right.requiresAny, [[listDrives.operation.op], listings]);
});

// A workbook found by its exact name in the drive root: the lookup seals the file's own checked metadata, so no listing is needed.
const tid = "00000000-0000-0000-0000-000000000001";
const sharepointIds = { tenantId: tid, siteId: "00000000-0000-0000-0000-000000000002", webId: "00000000-0000-0000-0000-000000000003",
  listId: "00000000-0000-0000-0000-000000000004" };
const rootItem = { id: "01ROOT", root: {}, folder: {}, parentReference: { driveId: drive }, sharepointIds };
const namedFile = { ...meta, sharepointIds,
  parentReference: { id: rootItem.id, driveId: drive, path: "/drives/" + drive + "/root:", siteId: sharepointIds.siteId } };
const namedCheck = origin + item + "?%24select=" + encodeURIComponent(rootChecks.join(","));

async function namedFixture(t: TestContext, found: Record<string, unknown> = namedFile) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const saved = new Map<string, string>();
  const calls: Request[] = [];
  const all = [listDrives, driveRootGet, rootByName, rootChildren, itemChildren, listWorksheets, listTables, listNames, ...selections,
    ...calculations];
  const reader = new MailReader(() => ({
    async get(_, key) { return saved.get(key); },
    async put(_, value, _expires, verify) {
      verify();
      const key = String(saved.size + 1).padStart(43, "x");
      saved.set(key, value);
      return key;
    },
  }), { exec(query, ...params) { return db.prepare(query).all(...params); } }, all);
  const grant: GraphGrant = {
    identity: { tid, oid }, clientId: "app", lineage: "first", generation: 1,
    revision: 1, rev: "current", policyVersion: "v1", rights: all.map(c => c.right),
    recheck() {},
    async dispatch(_id, prepare) { return prepare("synthetic")(); },
  };
  const responses: (() => Response)[] = [
    () => Response.json({ value: [{ id: drive, name: "OneDrive", driveType: "business", owner: { user: { id: oid } } }] }),
    () => Response.json(rootItem), () => Response.json(found),
  ];
  t.mock.method(globalThis, "fetch", async (req: Request) => {
    calls.push(req);
    return responses.shift()?.() ?? new Response(null, { status: 500 });
  });
  const driveId = (await reader.read(grant, listDrives.operation.op, {})).items[0]?.id;
  const rootId = (await reader.read(grant, driveRootGet.operation.op, { driveId })).items[0]?.id;
  const driveItemId = (await reader.read(grant, rootByName.operation.op, { driveId, driveItemId: rootId, name: found.name })).items[0]?.id;
  const around = (read: () => Response, after: Record<string, unknown> = found, before: Record<string, unknown> = found) =>
    responses.splice(0, responses.length,
      () => Response.json(before), () => Response.json({ id: session, persistChanges: false }, { status: 201 }), read,
      () => new Response(null, { status: 204 }), () => Response.json(after));
  return { reader, grant, calls, saved, around, responses, refs: { driveId, driveItemId } };
}

test("a workbook found by exact root name lists its sheets inside one unsaved session bound to the same checked file", async t => {
  const { reader, grant, calls, saved, around, refs } = await namedFixture(t);
  assert.equal(calls.length, 3);
  assert.match(String(refs.driveItemId), /^ref_/);
  around(() => Response.json({ value: [sheet] }));
  const result = await reader.read(grant, listWorksheets.operation.op, refs);
  assert.equal(result.complete, true);
  assert.equal("cursor" in result, false);
  assert.deepEqual(result.items.map(row => [row.name, row.position, row.visibility]), [["Sheet1", 0, "Visible"]]);
  assert.match(String(result.items[0]?.id), /^ref_/);
  assert.doesNotMatch(JSON.stringify(result), /odata|FC034FA8|opaque|c:\{1\}|01ROOT|Budget/);
  assert.deepEqual(calls.slice(3).map(req => [req.method, req.url, req.headers.get("Workbook-Session-Id")]), [
    ["GET", namedCheck, null], ["POST", origin + item + "/workbook/createSession", null],
    ["GET", origin + item + "/workbook/worksheets?%24select=id%2Cname%2Cposition%2Cvisibility&%24top=5", session],
    ["POST", origin + item + "/workbook/closeSession", session], ["GET", namedCheck, null],
  ]);
  assert.equal(await calls[4]?.text(), "{\"persistChanges\":false}");
  assert.ok(calls.every(req => !req.headers.has("Prefer") && req.redirect === "manual"));
  // The root folder is a sealed reference here, and the file record binds that same parent. No name, tag or session is stored.
  const records = [...saved.values()].map(record => JSON.parse(record));
  assert.doesNotMatch(JSON.stringify(records), /opaque|c:\{1\}|Budget\.xlsx/);
  assert.deepEqual(records.map(record => [record.kind, record.producer.id, JSON.stringify(record).includes("01ROOT")]), [
    ["files.drive", "files.drives.list", false], ["files.driveRoot", "files.drive.root.get", true],
    ["files.driveItem", "files.drive.root.byName.get", true], ["excel.worksheet", "excel.worksheets.list", false],
  ]);
  assert.deepEqual([records[2].items[0].file.kind, records[2].items[0].file.parentId], ["xlsx", "01ROOT"]);
});

test("a named workbook reference opens no other workbook read, and its sheets never cross to a listed reference", async t => {
  const { reader, grant, calls, around, responses, refs } = await namedFixture(t);
  around(() => Response.json({ value: [sheet] }));
  const worksheetId = (await reader.read(grant, listWorksheets.operation.op, refs)).items[0]?.id;
  const quiet = calls.length;
  for (const read of [listTables, listNames]) await assert.rejects(reader.read(grant, read.operation.op, refs), { code: "invalid_arguments" });
  for (const [index, read] of calculations.entries()) {
    const values = Object.fromEntries(numericFunctions[names[index]!]!.map(key => [key, 1]));
    await assert.rejects(reader.read(grant, read.operation.op, { ...refs, ...values }), { code: "invalid_arguments" });
  }
  for (const [index, read] of selections.entries()) {
    if (!onSheet(index)) continue;
    const input = { ...refs, worksheetId, ...(addressed(index) ? { address: "A1:B2" } : {}) };
    await assert.rejects(reader.read(grant, read.operation.op, input), { code: "invalid_arguments" });
  }
  assert.equal(calls.length, quiet);

  // The same file listed from the root is a separate reference: each one keeps its own sheets.
  responses.splice(0, responses.length, () => Response.json({ value: [namedFile] }));
  const listed = { driveId: refs.driveId, driveItemId: (await reader.read(grant, rootChildren.operation.op, { driveId: refs.driveId })).items[0]?.id };
  assert.notEqual(listed.driveItemId, refs.driveItemId);
  around(() => Response.json({ value: [sheet] }));
  const listedSheet = (await reader.read(grant, listWorksheets.operation.op, listed)).items[0]?.id;
  assert.equal(calls.at(-1)?.url, check);
  const sheetGet = selections[0]!.operation.op;
  const before = calls.length;
  await assert.rejects(reader.read(grant, sheetGet, { ...listed, worksheetId }), { code: "invalid_arguments" });
  await assert.rejects(reader.read(grant, sheetGet, { ...refs, worksheetId: listedSheet }), { code: "invalid_arguments" });
  assert.equal(calls.length, before);
  around(() => Response.json(sheet));
  assert.equal((await reader.read(grant, sheetGet, { ...listed, worksheetId: listedSheet })).items[0]?.name, "Sheet1");
});

test("a named workbook that changed, moved, pages or is another file type returns nothing", async t => {
  const { reader, grant, calls, around, refs } = await namedFixture(t);
  const op = listWorksheets.operation.op;
  const page = () => Response.json({ value: [sheet] });
  const moved = { ...namedFile, parentReference: { ...namedFile.parentReference, path: "/drives/" + drive + "/root:/Moved" } };
  const cases = [
    [1, namedFile, { ...namedFile, eTag: "\"{1},2\"" }], [1, namedFile, { ...namedFile, cTag: "\"c:{1},2\"" }], [1, namedFile, moved],
    [1, namedFile, { ...namedFile, id: "01OTHER" }], [1, namedFile, { ...namedFile, name: "Budget.xlsm" }],
    [5, { ...namedFile, eTag: "\"{1},2\"" }, namedFile], [5, { ...namedFile, cTag: "\"c:{1},2\"" }, namedFile], [5, moved, namedFile],
  ] as const;
  for (const [sent, after, first] of cases) {
    const from = calls.length;
    around(page, after, first);
    await assert.rejects(reader.read(grant, op, refs), { code: "provider_error" });
    assert.equal(calls.length - from, sent);
    if (sent === 5) assert.equal(calls[from + 3]?.url, origin + item + "/workbook/closeSession");
  }
  const from = calls.length;
  around(() => Response.json({ value: [sheet], "@odata.nextLink": origin + item + "/workbook/worksheets?$skip=5" }));
  await assert.rejects(reader.read(grant, op, refs), { code: "provider_error" });
  assert.equal(calls[from + 3]?.url, origin + item + "/workbook/closeSession");
  around(page);
  assert.equal((await reader.read(grant, op, refs)).items.length, 1);

  const document = { ...namedFile, name: "Budget.docx",
    file: { mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" } };
  const other = await namedFixture(t, document);
  assert.match(String(other.refs.driveItemId), /^ref_/);
  await assert.rejects(other.reader.read(other.grant, op, other.refs), { code: "invalid_arguments" });
  assert.equal(other.calls.length, 3);
});
// Calculators with true or false values. They are built and checked like the numeric ones. They are
// candidates listed apart from the workbook reads, and the release pins select which of them are offered.
const flagNames = Object.keys(booleanFunctions);
const flag = (key: string) => ["cumulative", "noSwitch", "logical"].includes(key);
const answers = (name: string) => ["isEven", "isOdd", "not"].includes(name);

test("18 calculators with true or false values are full-arity POST candidates listed apart from the workbook reads", () => {
  assert.equal(booleanCalculations.length, 18);
  assert.equal(Object.isFrozen(booleanCalculations), true);
  assert.deepEqual(booleanCalculations.map(read => read.operation.op), flagNames.map(name => "excel.functions." + name));
  const registered = new Set(reads.map(read => read.operation.op));
  assert.equal(reads.length, 138);
  assert.equal(booleanCalculations.some(read => registered.has(read.operation.op)), false);
  assert.equal(new Set([...reads, ...booleanCalculations].map(read => read.right.id)).size, 156);
  for (const [index, read] of booleanCalculations.entries()) {
    const name = flagNames[index]!;
    const keys = booleanFunctions[name]!;
    const kind = (key: string) => flag(key) ? "boolean" : "number";
    const value = answers(name) ? "boolean" : "number";
    const { transport, operation, right } = read;
    assert.equal(operation.topic, "excel.functions");
    assert.deepEqual([transport.method, transport.version, transport.target, transport.effect, transport.paging, transport.scope],
      ["POST", "v1.0", "me", "read", "single", "Files.ReadWrite"]);
    assert.equal(transport.path, "/me/drive/items/{driveItem-id}/workbook/functions/" + name);
    assert.equal(transport.documentation, "workbook");
    assert.equal(transport.operationId, "v1.0:resources/workbook.md#POST /me/drive/items/{}/workbook/functions/" + name);
    assert.equal(transport.sideEffectFree, "Evaluate only explicit scalar arguments in a non-persistent workbook session.");
    assert.equal(transport.projection, JSON.stringify({ value: { nullable: value }, error: { nullable: "string" } }));
    assert.deepEqual(right.scopes, ["Files.ReadWrite"]);
    assert.deepEqual(right.requiresAny, [["files.drives.list"], ["files.drive.root.children.list", "files.drive.item.children.list"]]);
    assert.ok(right.description.startsWith("Calculate the Excel worksheet function " + name +
      " from the numbers and true or false values you give for " + keys.join(", ") + ". "), name);
    assert.match(right.description, /carries those values alone and names no cell, range or formula, so it sends no edit to the workbook\./);
    assert.match(right.description, /Files\.ReadWrite, a permission that can also change your files/);
    assert.match(right.description, /temporary session that never saves\. It is closed afterwards or left to expire\./);
    assert.deepEqual(operation.label, { en: "Calculate " + name, es: "Calcular " + name, ja: name + " を計算" });
    assert.equal(operation.js, JSON.stringify(operation.op) + "(args:{driveId:string,driveItemId:string," +
      keys.map(key => key + ":" + kind(key)).join(",") + "}):Promise<{items:{value:" + value +
      "|null,error:string|null}[],complete:boolean}>");
    assert.deepEqual(operation.args.required, ["driveId", "driveItemId", ...keys]);
    assert.equal(operation.args.additionalProperties, false);
    const bound = pinned(read, Object.fromEntries(keys.map(key => [key, kind(key)])));
    assert.deepEqual(Object.entries(bound.body), keys.map(key => [key, key]));
    assert.equal(bound.produces, undefined);
  }
  assert.equal(booleanCalculations.filter(read => /value:boolean/.test(read.operation.js)).length, 3);
  assert.equal(booleanCalculations.filter(read => /:boolean[,}]/.test(read.operation.js.split("Promise")[0]!)).length, 16);
});

test("a calculator with true or false values keeps each argument to its own type and order", () => {
  for (const [index, read] of booleanCalculations.entries()) {
    const name = flagNames[index]!;
    const keys = booleanFunctions[name]!;
    const values = Object.fromEntries(keys.map((key, position) => [key, flag(key) ? position % 2 === 0 : position + 0.5]));
    const step = read.plan({ ...args, ...values });
    assert.equal(step.url.href, "https://graph.microsoft.com" + item + "/workbook/functions/" + name);
    assert.equal(step.method, "POST");
    assert.equal(step.single, true);
    assert.equal(step.body, JSON.stringify(values));
    for (const key of keys) {
      const wrong = flag(key) ? [1, 0, "true", "TRUE", null, [true], { value: true }, undefined]
        : [true, false, "1", "=1+1", "A1", null, [1], { address: "A1" }, Infinity, NaN, 1e308, undefined];
      for (const value of wrong) {
        assert.throws(() => read.plan({ ...args, ...values, [key]: value }), { message: "invalid_arguments" },
          name + " " + key + " " + JSON.stringify(value));
      }
    }
    for (const bad of [{ ...args, ...values, extra: true }, { ...args, ...values, address: "A1" },
      { ...args, ...values, formula: "=TRUE()" }, { ...args, ...values, sessionId: "cluster=A" },
      { ...args, ...values, persistChanges: true }, { ...values, driveItemId: book }, { ...values, driveId: drive }]) {
      assert.throws(() => read.plan(bad), { message: "invalid_arguments" }, name + " " + JSON.stringify(bad));
    }
  }
  const dist = booleanCalculations[flagNames.indexOf("norm_Dist")]!;
  assert.equal(dist.plan({ ...args, cumulative: false, standardDev: 2, mean: 10, x: 12 }).body,
    '{"x":12,"mean":10,"standardDev":2,"cumulative":false}');
});

test("every calculator with true or false values runs in one unsaved session and returns only its own result type", async t => {
  const { reader, grant, calls, around, refs } = await fixture(t, "business", file, booleanCalculations);
  for (const [index, read] of booleanCalculations.entries()) {
    const name = flagNames[index]!;
    const values = Object.fromEntries(booleanFunctions[name]!.map((key, position) => [key, flag(key) ? true : position + 1]));
    const value = answers(name) ? index % 2 === 0 : index + 0.25;
    const from = calls.length;
    around(() => Response.json({ "@odata.type": "#microsoft.graph.workbookFunctionResult", error: null, value }));
    assert.deepEqual(await reader.read(grant, read.operation.op, { ...refs, ...values }),
      { complete: true, items: [{ value, error: null }] }, name);
    assert.deepEqual(calls.slice(from).map(req => [req.method, req.url, req.headers.get("Workbook-Session-Id")]), [
      ["GET", check, null], ["POST", origin + item + "/workbook/createSession", null],
      ["POST", origin + item + "/workbook/functions/" + name, session],
      ["POST", origin + item + "/workbook/closeSession", session], ["GET", check, null],
    ]);
    assert.equal(await calls[from + 1]?.text(), "{\"persistChanges\":false}");
    assert.equal(await calls[from + 2]?.text(), JSON.stringify(values));
    for (const other of [answers(name) ? 1 : true, "TRUE", [[value]], { value }]) {
      around(() => Response.json({ error: null, value: other }));
      await assert.rejects(reader.read(grant, read.operation.op, { ...refs, ...values }), { code: "provider_error" },
        name + " " + JSON.stringify(other));
    }
    around(() => Response.json({ value: null, error: "#NUM! in Sheet1!$A$1" }));
    assert.deepEqual(await reader.read(grant, read.operation.op, { ...refs, ...values }),
      { complete: true, items: [{ value: null, error: "calculation_failed" }] });
  }
  assert.ok(calls.every(req => !req.headers.has("Prefer") && req.redirect === "manual"));
});

test("a calculator with true or false values is unavailable without its own right and unknown when not supplied", async t => {
  const not = booleanCalculations[flagNames.indexOf("not")]!;
  const isEven = booleanCalculations[flagNames.indexOf("isEven")]!;
  const { reader, grant, calls, refs } = await fixture(t, "business", file, booleanCalculations);
  const files = [listDrives.right, rootChildren.right];
  for (const rights of [files, [...files, isEven.right], [...files, ...calculations.map(read => read.right)], [not.right]]) {
    await assert.rejects(reader.read({ ...grant, rights }, not.operation.op, { ...refs, logical: true }), { code: "unavailable" });
  }
  for (const bad of [{ ...refs, logical: 1 }, { ...refs, logical: "true" }, { ...refs }, { ...args, logical: true }]) {
    await assert.rejects(reader.read(grant, not.operation.op, bad), { code: "invalid_arguments" }, JSON.stringify(bad));
  }
  assert.equal(calls.length, 2);
  const plain = await fixture(t);
  await assert.rejects(plain.reader.read({ ...plain.grant, rights: [...plain.grant.rights, not.right] }, not.operation.op,
    { ...plain.refs, logical: true }));
  assert.equal(plain.calls.length, 2);
});
// Calculators over date serial numbers and over short text. They are built and checked like the numeric ones.
// They are candidates listed apart from the workbook reads, and the release pins select which of them are offered.
type Kind = "number" | "boolean" | "text";
const families = [
  {
    title: "date", held: dateCalculations, topic: "excel.functions.dates", names: Object.keys(dateFunctions).filter(name => name !== "days360"),
    keys: (name: string) => dateFunctions[name]!, kind: (_: string, key: string): Kind => key === "calcMethod" ? "boolean" : "number",
    value: () => "number",
  },
  {
    title: "text", held: textCalculations, topic: "excel.functions.text", names: Object.keys(textFunctions),
    keys: (name: string) => textFunctions[name]!.keys,
    kind: (name: string, key: string): Kind => textFunctions[name]!.text.includes(key) ? "text" : "number",
    value: (name: string) => textFunctions[name]!.result === "text" ? "string" : textFunctions[name]!.result,
  },
] as const;
const typed = { number: "number", boolean: "boolean", text: "string" } as const;
const given = (kind: Kind, position: number) => kind === "text" ? "T" + position : kind === "boolean" ? position % 2 === 0 : position + 0.5;
const refused: Record<Kind, unknown[]> = {
  number: [true, false, "1", "=1+1", "A1", null, [1], { address: "A1" }, Infinity, NaN, 1e308, undefined],
  boolean: [1, 0, "true", "TRUE", null, [true], { value: true }, undefined],
  text: [1, true, "", "x".repeat(257), "a\u0000b", "a\nb", "\ud800", null, ["a"], { text: "a" }, undefined],
};

for (const family of families) {
  test(family.held.length + " " + family.title + " calculators are full-arity POST candidates on their own topic, listed apart from the workbook reads", () => {
    assert.equal(family.held.length, family.title === "date" ? 43 : 54);
    assert.equal(Object.isFrozen(family.held), true);
    assert.deepEqual(family.held.map(read => read.operation.op), family.names.map(name => "excel.functions." + name));
    const registered = new Set([...reads, ...booleanCalculations].map(read => read.operation.op));
    assert.equal(family.held.some(read => registered.has(read.operation.op)), false);
    for (const [index, read] of family.held.entries()) {
      const name = family.names[index]!;
      const keys = family.keys(name);
      const kinds = keys.map(key => family.kind(name, key));
      const value = family.value(name);
      const { transport, operation, right } = read;
      assert.equal(operation.topic, family.topic);
      assert.deepEqual([transport.method, transport.version, transport.target, transport.effect, transport.paging, transport.scope],
        ["POST", "v1.0", "me", "read", "single", "Files.ReadWrite"]);
      assert.equal(transport.path, "/me/drive/items/{driveItem-id}/workbook/functions/" + name);
      assert.equal(transport.documentation, "workbook");
      assert.equal(transport.operationId, "v1.0:resources/workbook.md#POST /me/drive/items/{}/workbook/functions/" + name);
      assert.equal(transport.sideEffectFree, "Evaluate only explicit scalar arguments in a non-persistent workbook session.");
      assert.equal(transport.projection, JSON.stringify({ value: { nullable: value }, error: { nullable: "string" } }));
      assert.deepEqual(right.scopes, ["Files.ReadWrite"]);
      assert.deepEqual(right.requiresAny, [["files.drives.list"], ["files.drive.root.children.list", "files.drive.item.children.list"]]);
      const mixed = new Set(kinds).size > 1;
      const words = mixed ? (kinds.includes("text") ? "text and numbers" : "numbers and true or false values")
        : kinds[0] === "text" ? "text" : "numbers";
      assert.ok(right.description.startsWith("Calculate the Excel worksheet function " + name + " from the " + words +
        " you give for " + keys.join(", ") + ". "), name);
      assert.match(right.description, /alone and names no cell, range or formula, so it sends no edit to the workbook\./);
      assert.match(right.description, /Files\.ReadWrite, a permission that can also change your files/);
      assert.match(right.description, /temporary session that never saves\. It is closed afterwards or left to expire\./);
      assert.equal(/date system of that workbook, which starts in 1900 or in 1904/.test(right.description), family.title === "date", name);
      assert.equal(/sent to Microsoft as written, and text that starts with =, \+, - or @ is refused\./.test(right.description),
        kinds.includes("text"), name);
      assert.equal(/The answer is text and can follow the regional settings of that workbook\./.test(right.description),
        value === "string", name);
      assert.deepEqual(operation.label, { en: "Calculate " + name, es: "Calcular " + name, ja: name + " を計算" });
      assert.equal(operation.js, JSON.stringify(operation.op) + "(args:{driveId:string,driveItemId:string," +
        keys.map((key, position) => key + ":" + typed[kinds[position]!]).join(",") + "}):Promise<{items:{value:" + value +
        "|null,error:string|null}[],complete:boolean}>");
      assert.deepEqual(operation.args.required, ["driveId", "driveItemId", ...keys]);
      assert.equal(operation.args.additionalProperties, false);
      const bound = pinned(read, Object.fromEntries(keys.map((key, position) => [key, kinds[position]!])));
      assert.deepEqual(Object.entries(bound.body), keys.map(key => [key, key]));
      assert.equal(bound.produces, undefined);
    }
  });

  test("a " + family.title + " calculator keeps each argument to its own type and order", () => {
    for (const [index, read] of family.held.entries()) {
      const name = family.names[index]!;
      const keys = family.keys(name);
      const values = Object.fromEntries(keys.map((key, position) => [key, given(family.kind(name, key), position)]));
      const step = read.plan({ ...args, ...values });
      assert.equal(step.url.href, "https://graph.microsoft.com" + item + "/workbook/functions/" + name);
      assert.equal(step.method, "POST");
      assert.equal(step.single, true);
      assert.equal(step.body, JSON.stringify(values));
      for (const key of keys) {
        for (const value of refused[family.kind(name, key)]) {
          assert.throws(() => read.plan({ ...args, ...values, [key]: value }), { message: "invalid_arguments" },
            name + " " + key + " " + JSON.stringify(value));
        }
      }
      for (const bad of [{ ...args, ...values, extra: true }, { ...args, ...values, address: "A1" },
        { ...args, ...values, formula: "=TRUE()" }, { ...args, ...values, sessionId: "cluster=A" },
        { ...args, ...values, persistChanges: true }, { ...values, driveItemId: book }, { ...values, driveId: drive }]) {
        assert.throws(() => read.plan(bad), { message: "invalid_arguments" }, name + " " + JSON.stringify(bad));
      }
    }
  });

  test("every " + family.title + " calculator runs in one unsaved session and returns only its own result type", async t => {
    const { reader, grant, calls, around, refs } = await fixture(t, "business", file, family.held);
    for (const [index, read] of family.held.entries()) {
      const name = family.names[index]!;
      const values = Object.fromEntries(family.keys(name).map((key, position) => [key, given(family.kind(name, key), position)]));
      const kind = family.value(name);
      const value = kind === "string" ? name + " é 文字 1,5" : kind === "boolean" ? index % 2 === 0 : index + 0.25;
      const from = calls.length;
      around(() => Response.json({ "@odata.type": "#microsoft.graph.workbookFunctionResult", error: null, value }));
      assert.deepEqual(await reader.read(grant, read.operation.op, { ...refs, ...values }),
        { complete: true, items: [{ value, error: null }] }, name);
      assert.deepEqual(calls.slice(from).map(req => [req.method, req.url, req.headers.get("Workbook-Session-Id")]), [
        ["GET", check, null], ["POST", origin + item + "/workbook/createSession", null],
        ["POST", origin + item + "/workbook/functions/" + name, session],
        ["POST", origin + item + "/workbook/closeSession", session], ["GET", check, null],
      ]);
      assert.equal(await calls[from + 1]?.text(), "{\"persistChanges\":false}");
      assert.equal(await calls[from + 2]?.text(), JSON.stringify(values));
      const others = kind === "string" ? [1, true, [[value]], { value }, "a\u0007b", "x".repeat(1025)]
        : kind === "boolean" ? [1, "TRUE", [[value]], { value }] : [true, "1", [[value]], { value }];
      for (const other of others) {
        around(() => Response.json({ error: null, value: other }));
        await assert.rejects(reader.read(grant, read.operation.op, { ...refs, ...values }), { code: "provider_error" },
          name + " " + JSON.stringify(other));
      }
      around(() => Response.json({ value: null, error: "#VALUE! in Sheet1!$A$1" }));
      assert.deepEqual(await reader.read(grant, read.operation.op, { ...refs, ...values }),
        { complete: true, items: [{ value: null, error: "calculation_failed" }] });
    }
    assert.ok(calls.every(req => !req.headers.has("Prefer") && req.redirect === "manual"));
  });
}

test("date and text calculators add 97 distinct rights and leave days360 and unbounded text functions out", () => {
  const every = [...reads, ...booleanCalculations, ...dateCalculations, ...textCalculations];
  assert.equal(reads.length, 138);
  assert.equal(new Set(every.map(read => read.right.id)).size, 253);
  assert.equal(new Set(every.map(read => read.operation.op)).size, 253);
  for (const name of ["days360", "rept", "substitute", "char", "code", "unichar", "hyperlink", "text", "value", "dateValue",
    "timeValue", "now", "today", "networkDays", "workDay", "concatenate", "t", "clean", "fixed", "dollar"]) {
    assert.equal(every.some(read => read.operation.op.toLowerCase() === ("excel.functions." + name).toLowerCase()), false, name);
  }
  assert.deepEqual([...new Set(dateCalculations.map(read => read.operation.topic))], ["excel.functions.dates"]);
  assert.deepEqual([...new Set(textCalculations.map(read => read.operation.topic))], ["excel.functions.text"]);
  assert.equal(textCalculations.filter(read => /value:string/.test(read.operation.js)).length, 39);
  assert.equal(textCalculations.filter(read => /value:boolean/.test(read.operation.js)).length, 1);
  assert.equal(dateCalculations.filter(read => /:boolean[,}]/.test(read.operation.js.split("Promise")[0]!)).length, 1);
});

test("days360 is one held calculator whose flag is given as european and sent as method", () => {
  const read = dayCountCalculation;
  const { transport, operation, right } = read;
  const every = [...reads, ...booleanCalculations, ...dateCalculations, ...textCalculations];
  assert.equal(every.some(other => other.operation.op === operation.op || other.right.id === right.id), false);
  assert.deepEqual(dateFunctions.days360, ["startDate", "endDate", "method"]);
  assert.equal(operation.op, "excel.functions.days360");
  assert.equal(operation.topic, "excel.functions.dates");
  assert.deepEqual([transport.method, transport.version, transport.target, transport.effect, transport.paging, transport.scope],
    ["POST", "v1.0", "me", "read", "single", "Files.ReadWrite"]);
  assert.equal(transport.path, "/me/drive/items/{driveItem-id}/workbook/functions/days360");
  assert.equal(transport.documentation, "workbook");
  assert.equal(transport.operationId, "v1.0:resources/workbook.md#POST /me/drive/items/{}/workbook/functions/days360");
  assert.equal(transport.sideEffectFree, "Evaluate only explicit scalar arguments in a non-persistent workbook session.");
  assert.equal(transport.projection, JSON.stringify({ value: { nullable: "number" }, error: { nullable: "string" } }));
  assert.deepEqual(right.scopes, ["Files.ReadWrite"]);
  assert.deepEqual(right.requiresAny, [["files.drives.list"], ["files.drive.root.children.list", "files.drive.item.children.list"]]);
  assert.ok(right.description.startsWith("Calculate the Excel worksheet function days360 from the numbers and true or false" +
    " value you give for startDate, endDate, european. "));
  assert.match(right.description, /Give european as true to count with the European 30\/360 method, or as false to count with the US \(NASD\) method\./);
  assert.match(right.description, /date system of that workbook, which starts in 1900 or in 1904/);
  assert.match(right.description, /alone and names no cell, range or formula, so it sends no edit to the workbook\./);
  assert.match(right.description, /Files\.ReadWrite, a permission that can also change your files/);
  assert.match(right.description, /temporary session that never saves\. It is closed afterwards or left to expire\./);
  assert.deepEqual(operation.label, { en: "Calculate days360", es: "Calcular days360", ja: "days360 を計算" });
  assert.equal(operation.js, "\"excel.functions.days360\"(args:{driveId:string,driveItemId:string,startDate:number," +
    "endDate:number,european:boolean}):Promise<{items:{value:number|null,error:string|null}[],complete:boolean}>");
  assert.deepEqual(operation.args.required, ["driveId", "driveItemId", "startDate", "endDate", "european"]);
  assert.equal(operation.args.additionalProperties, false);
  const bound = pinned(read, { startDate: "number", endDate: "number", european: "boolean" });
  assert.deepEqual(Object.entries(bound.body), [["startDate", "startDate"], ["endDate", "endDate"], ["method", "european"]]);
  assert.equal(bound.produces, undefined);

  const values = { startDate: 45000, endDate: 45030.5 };
  for (const european of [true, false]) {
    const step = read.plan({ ...args, ...values, european });
    assert.equal(step.url.href, "https://graph.microsoft.com" + item + "/workbook/functions/days360");
    assert.equal(step.method, "POST");
    assert.equal(step.single, true);
    assert.equal(step.body, JSON.stringify({ ...values, method: european }));
  }
  for (const european of ["european", "us", "TRUE", 1, 0, null, [true], { value: true }, undefined]) {
    assert.throws(() => read.plan({ ...args, ...values, european }), { message: "invalid_arguments" }, JSON.stringify(european));
  }
  for (const key of ["startDate", "endDate"]) {
    for (const value of refused.number) {
      assert.throws(() => read.plan({ ...args, ...values, european: true, [key]: value }), { message: "invalid_arguments" },
        key + " " + JSON.stringify(value));
    }
  }
  for (const bad of [{ ...args, ...values, method: true }, { ...args, ...values, european: true, method: true },
    { ...args, ...values, european: true, method: false }, { ...args, ...values, european: true, extra: 1 },
    { ...args, ...values, european: true, formula: "=DAYS360(1,2)" }, { ...args, ...values, european: true, address: "A1" },
    { ...values, european: true, driveItemId: book }]) {
    assert.throws(() => read.plan(bad), { message: "invalid_arguments" }, JSON.stringify(bad));
  }
});

test("days360 runs in one unsaved session, sends the flag as method and returns only a number", async t => {
  const read = dayCountCalculation;
  const { reader, grant, calls, around, refs } = await fixture(t, "business", file, [read]);
  const values = { startDate: 45000, endDate: 45030 };
  for (const european of [true, false]) {
    const from = calls.length;
    around(() => Response.json({ "@odata.type": "#microsoft.graph.workbookFunctionResult", error: null, value: 30 }));
    assert.deepEqual(await reader.read(grant, read.operation.op, { ...refs, ...values, european }),
      { complete: true, items: [{ value: 30, error: null }] });
    assert.deepEqual(calls.slice(from).map(req => [req.method, req.url, req.headers.get("Workbook-Session-Id")]), [
      ["GET", check, null], ["POST", origin + item + "/workbook/createSession", null],
      ["POST", origin + item + "/workbook/functions/days360", session],
      ["POST", origin + item + "/workbook/closeSession", session], ["GET", check, null],
    ]);
    assert.equal(await calls[from + 1]?.text(), "{\"persistChanges\":false}");
    assert.equal(await calls[from + 2]?.text(), JSON.stringify({ ...values, method: european }));
  }
  for (const other of [true, "30", [[30]], { value: 30 }]) {
    around(() => Response.json({ error: null, value: other }));
    await assert.rejects(reader.read(grant, read.operation.op, { ...refs, ...values, european: true }), { code: "provider_error" },
      JSON.stringify(other));
  }
  around(() => Response.json({ value: null, error: "#VALUE! in Sheet1!$A$1" }));
  assert.deepEqual(await reader.read(grant, read.operation.op, { ...refs, ...values, european: false }),
    { complete: true, items: [{ value: null, error: "calculation_failed" }] });
  const before = calls.length;
  for (const bad of [{ ...refs, ...values }, { ...refs, ...values, method: true }, { ...refs, ...values, european: 1 },
    { ...refs, ...values, european: true, method: true }]) {
    await assert.rejects(reader.read(grant, read.operation.op, bad), { code: "invalid_arguments" }, JSON.stringify(bad));
  }
  assert.equal(calls.length, before);
  await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(right => right.id !== read.right.id) },
    read.operation.op, { ...refs, ...values, european: true }), { code: "unavailable" });
  assert.equal(calls.length, before);
  assert.ok(calls.every(req => !req.headers.has("Prefer") && req.redirect === "manual"));
});

test("a text calculator refuses text that starts like a formula before any workbook request and accepts an empty answer", async t => {
  const names = Object.keys(textFunctions);
  const upper = textCalculations[names.indexOf("upper")]!;
  const replace = textCalculations[names.indexOf("replace")]!;
  const left = textCalculations[names.indexOf("left")]!;
  const { reader, grant, calls, around, refs } = await fixture(t, "business", file, textCalculations);
  for (const text of ["=1+1", "=SUM(A1:A9)", "+1", "-1", "@SUM(A1)", "  =A1", "＝A1", "＋1", "－1", "＠A1", "=cmd|' /C calc'!A0"]) {
    await assert.rejects(reader.read(grant, upper.operation.op, { ...refs, text }), { code: "invalid_arguments" }, text);
    await assert.rejects(reader.read(grant, replace.operation.op, { ...refs, oldText: "plain", startNum: 1, numChars: 1, newText: text }),
      { code: "invalid_arguments" }, text);
  }
  assert.equal(calls.length, 2);
  around(() => Response.json({ error: null, value: "" }));
  assert.deepEqual(await reader.read(grant, left.operation.op, { ...refs, text: "a = b + c - d @ e", numChars: 0 }),
    { complete: true, items: [{ value: "", error: null }] });
  assert.equal(await calls[4]?.text(), '{"text":"a = b + c - d @ e","numChars":0}');
});

test("a date or text calculator is unavailable without its own right and unknown when not supplied", async t => {
  const upper = textCalculations[Object.keys(textFunctions).indexOf("upper")]!;
  const edate = dateCalculations.find(read => read.operation.op === "excel.functions.edate")!;
  const { reader, grant, calls, refs } = await fixture(t, "business", file, [...dateCalculations, ...textCalculations]);
  const files = [listDrives.right, rootChildren.right];
  for (const rights of [files, [...files, edate.right], [...files, ...calculations.map(read => read.right)], [upper.right]]) {
    await assert.rejects(reader.read({ ...grant, rights }, upper.operation.op, { ...refs, text: "abc" }), { code: "unavailable" });
  }
  for (const rights of [files, [...files, upper.right], [edate.right]]) {
    await assert.rejects(reader.read({ ...grant, rights }, edate.operation.op, { ...refs, startDate: 45000, months: 1 }),
      { code: "unavailable" });
  }
  for (const bad of [{ ...refs, text: 1 }, { ...refs }, { ...args, text: "abc" }, { ...refs, text: "abc", numChars: 1 }]) {
    await assert.rejects(reader.read(grant, upper.operation.op, bad), { code: "invalid_arguments" }, JSON.stringify(bad));
  }
  assert.equal(calls.length, 2);
  const plain = await fixture(t);
  await assert.rejects(plain.reader.read({ ...plain.grant, rights: [...plain.grant.rights, upper.right] }, upper.operation.op,
    { ...plain.refs, text: "abc" }));
  assert.equal(plain.calls.length, 2);
});
