import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { trustedReads } from "../../../../scripts/catalog/resolution.ts";
import { MailReader, type GraphGrant } from "../../src/transport.ts";
import { listNames, listTables, listWorksheets, reads } from "../../src/reads/excel.ts";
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

test("three unregistered workbook reads, each a documented v1.0 GET that discloses Files.ReadWrite", () => {
  assert.deepEqual(reads, [listWorksheets, listTables, listNames]);
  assert.equal(Object.isFrozen(reads), true);
  assert.equal(trustedReads(reads).length, 3);
  for (const read of reads) {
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
  assert.equal(new Set(reads.flatMap(read => Object.values(read.operation.label))).size, 9);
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

test("every read pins the file check and a session that cannot save around its own request", () => {
  for (const read of reads) {
    const { transport } = read;
    const bound = JSON.parse(transport.preconditions);
    assert.deepEqual(bound.args, { driveId: "driveId", driveItemId: "driveItemId" });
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
  }
  assert.deepEqual(JSON.parse(listWorksheets.transport.preconditions).produces, { field: "id", kind: "excel.worksheet" });
  assert.deepEqual(JSON.parse(listTables.transport.preconditions).produces, { field: "id", kind: "excel.table" });
  assert.equal(JSON.parse(listNames.transport.preconditions).produces, undefined);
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
  const all = [listDrives, rootChildren, ...reads];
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
      for (const read of reads) await assert.rejects(reader.read(grant, read.operation.op, refs), { code: "invalid_arguments" });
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

