import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { trustedReads } from "../../../../scripts/catalog/resolution.ts";
import { numericFunctions } from "../../src/numeric-functions.ts";
import { MailReader, type GraphGrant } from "../../src/transport.ts";
import { calculations, listNames, listTables, listWorksheets, reads } from "../../src/reads/excel.ts";
import { listDrives, rootChildren } from "../../src/reads/files.ts";

const drive = "b!ISJs1WRro0y0EWgkUYcktDa0mE8zSlFEqFzqRn70Zwp1CEtDEBZgQICPkRbil_5Z";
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
  assert.deepEqual(reads, [...lists, ...calculations]);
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
function pinned(read: (typeof reads)[number] | (typeof calculations)[number], extra: Record<string, string> = {}) {
  const { transport } = read;
  const bound = JSON.parse(transport.preconditions);
  assert.deepEqual(bound.args, { driveId: "driveId", driveItemId: "driveItemId", ...extra });
  assert.deepEqual(bound.ids, { "driveItem-id": "driveItemId" });
  assert.deepEqual(bound.consumes, {
    driveId: { kind: "files.drive", from: [listDrives.operation.op] },
    driveItemId: { kind: "files.driveItem", from: [rootChildren.operation.op, "files.drive.item.children.list"], parents: ["driveId"] },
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
  assert.deepEqual(reads.slice(3), calculations);
  assert.equal(trustedReads(reads).length, 119);
  assert.equal(new Set(reads.map(read => read.operation.op)).size, 119);
  assert.equal(new Set(reads.map(read => read.right.id)).size, 119);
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

async function fixture(t: TestContext, driveType = "business", listed: Record<string, unknown> = file) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const saved = new Map<string, string>();
  const calls: Request[] = [];
  const all = [listDrives, rootChildren, listWorksheets, listTables, listNames, ...calculations];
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
  const around = (read: () => Response, after: Record<string, unknown> = meta) => responses.splice(0, responses.length,
    () => Response.json(meta), () => Response.json({ id: session, persistChanges: false }, { status: 201 }), read,
    () => new Response(null, { status: 204 }), () => Response.json(after));
  return { reader, grant, calls, saved, around, refs: { driveId, driveItemId } };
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
