import { driveWorkbookSpecs } from "../src/workbook-drive.ts";
import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { graphObject, MailReader, type GraphGrant } from "../src/transport.ts";
import { defineRead, type ReadContract } from "../src/contracts.ts";
import { booleanFunctions } from "../src/boolean-functions.ts";
import { dateFunctions } from "../src/date-functions.ts";
import { textFunctions } from "../src/text-functions.ts";
import { numericFunctions } from "../src/numeric-functions.ts";
import { workbookDigest } from "../src/workbook.ts";

const base = {
  op: "fixture.items", topic: "fixture.rows", source: "Fixture", revision: "1", effect: "read",
  label: { en: "List", es: "Lista", ja: "一覧" }, terms: "rows", description: "List rows.", example: {},
  scope: "Files.Read", version: "v1.0", method: "GET", target: "me", path: "/me/drives",
  operationId: "fixture.List", documentation: "fixture-list", paging: "page", fields: { id: "driveId" },
} as const;
const driveId = "b!local";
const driveItemId = "book";
const file = {
  id: driveItemId, name: "Local.xlsx", file: { mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" },
  parentReference: { driveId, id: "folder" }, eTag: '"version-1"',
};
const driveRule = { kind: "files.drive", from: ["files.drives.list"] } as const;
const children = {
  ...base, op: "files.drive.root.children.list", path: "/drives/{drive-id}/root/children", target: "drives",
  args: { driveId: "driveId" }, ids: { "drive-id": "driveId" }, example: { driveId }, fields: { id: "driveItemId" },
  consumes: { driveId: driveRule }, produces: { field: "id", kind: "files.driveItem" },
  matchArgs: { "parentReference.driveId": "driveId" }, localItem: true, workbookEvidence: true,
} as const;

test("only local versioned xlsx files receive a location-bound snapshot", () => {
  const digest = workbookDigest(file);
  assert.ok(digest);
  assert.equal(digest.length, 43);
  for (const bad of [{ id: "" }, { package: {} }, { remoteItem: {} }, { folder: {} }, { file: { mimeType: "text/plain" } },
    { name: "book.xls" }, { name: "book.xlsx.exe" }, { name: "sub/book.xlsx" }, { eTag: null }, { eTag: "" },
    { parentReference: { driveId } }]) assert.equal(workbookDigest({ ...file, ...bad }), undefined);
  for (const change of [{ id: "other" }, { eTag: "version2" }, { name: "renamed.xlsx" },
    { parentReference: { driveId: "b!other", id: "folder" } }, { parentReference: { driveId, id: "other" } }]) {
    assert.notEqual(workbookDigest({ ...file, ...change }), digest);
  }
  const step = defineRead(children).plan({ driveId });
  assert.equal(step.url.searchParams.get("$select"), "id,parentReference,remoteItem,name,file,folder,eTag,package");
  assert.deepEqual(step.project(file), { id: driveItemId });
  assert.throws(() => defineRead({ ...children, localItem: undefined }));
  assert.throws(() => defineRead({ ...children, fields: { id: "driveItemId", eTag: "string" } }));
});

const drive = defineRead({ ...base, op: "files.drives.list", ownDrive: true,
  produces: { field: "id", kind: "files.drive" } });
const entries = defineRead(children);
const worksheet = {
  ...base, workbook: true, scope: "Files.ReadWrite", op: "fixture.worksheets", documentation: "workbook-list-worksheets",
  path: "/me/drive/items/{driveItem-id}/workbook/worksheets", ids: { "driveItem-id": "driveItemId" },
  args: { driveId: "driveId", driveItemId: "driveItemId" }, example: { driveId, driveItemId }, fields: { name: "string" },
  consumes: { driveId: driveRule, driveItemId: { kind: "files.driveItem", from: [children.op], parents: ["driveId"] } },
} as const;
const sheets = defineRead(worksheet);
const root = "https://graph.microsoft.com/v1.0/me/drive/items/book";
const expected = root + "?%24select=id%2Cname%2Cfile%2Cfolder%2CremoteItem%2CparentReference%2CeTag%2Cpackage%2CcTag";
const meta = { ...file, cTag: "content-v1" };
const session = "cluster=opaque-session&session=abc%2B123";

async function fixture(t: TestContext, driveType = "business", item = file, consumer = sheets, additional: ReadContract[] = []) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const saved = new Map<string, string>();
  const calls: Request[] = [];
  const reads = [drive, entries, consumer, ...additional];
  const reader = new MailReader(() => ({
    async get(_, key) { return saved.get(key); },
    async put(_, value, _expires, check) {
      check();
      const key = String(saved.size + 1).padStart(43, "x");
      saved.set(key, value);
      return key;
    },
  }), { exec(query, ...params) { return db.prepare(query).all(...params); } }, reads);
  const grant: GraphGrant = {
    identity: { tid: "tenant", oid: "subject" }, clientId: "app", lineage: "first", generation: 1,
    revision: 1, rev: "current", policyVersion: "v1", rights: reads.map(c => c.right),
    recheck() {},
    async dispatch(id, prepare) {
      const start = prepare("synthetic");
      this.recheck();
      if (calls.length >= 2) assert.ok(reads.slice(2).some(read => read.operation.op === id));
      const before = calls.length;
      const pending = start();
      assert.equal(calls.length, before + 1);
      const result = await pending;
      this.recheck();
      return result;
    },
  };
  const responses = [
    () => Response.json({ value: [{ id: driveId, owner: { user: { id: grant.identity.oid } }, driveType }] }),
    () => Response.json({ value: [item] }),
    () => Response.json(meta),
    () => Response.json({ id: session, persistChanges: false }, { status: 201 }),
    () => Response.json({ value: [{ name: "Sheet", secret: "hidden" }] }),
    () => new Response(null, { status: 204 }),
    () => Response.json(meta),
  ];
  t.mock.method(globalThis, "fetch", async (req: Request) => {
    calls.push(req);
    return responses.shift()?.() ?? new Response(null, { status: 500 });
  });
  const selected = (await reader.read(grant, drive.operation.op, {})).items[0]?.id;
  const book = (await reader.read(grant, children.op, { driveId: selected })).items[0]?.id;
  const args = { driveId: selected, driveItemId: book };
  return { reader, grant, args, calls, saved, responses, run: () => reader.read(grant, worksheet.op, args) };
}

test("one isolated non-persistent workbook read binds all five requests to the same verified file", async t => {
  const { calls, run, saved } = await fixture(t);
  assert.deepEqual(await run(), { items: [{ name: "Sheet" }], complete: true });
  assert.deepEqual(calls.slice(2).map(req => [req.method, req.url, req.headers.get("Workbook-Session-Id")]), [
    ["GET", expected, null], ["POST", root + "/workbook/createSession", null],
    ["GET", root + "/workbook/worksheets?%24select=name&%24top=5", session],
    ["POST", root + "/workbook/closeSession", session], ["GET", expected, null],
  ]);
  assert.equal(await calls[3]?.text(), '{"persistChanges":false}');
  assert.ok(calls.every(req => !req.headers.has("Prefer") && req.redirect === "manual"));
  assert.doesNotMatch([...saved.values()].join(), /opaque-session|content-v1|version-1|Local.xlsx|folder/);
  assert.doesNotMatch(sheets.operation.js, /cursor/);
  assert.equal(JSON.parse(sheets.transport.preconditions).workbookHelpers.length, 3);
  assert.throws(() => defineRead({ ...worksheet, scope: "Files.Read" }));
  assert.throws(() => defineRead({ ...worksheet, workbook: undefined }));
  assert.throws(() => defineRead({ ...worksheet, path: worksheet.path + "/range" }));
  assert.throws(() => defineRead({ ...worksheet, version: "beta" }));
});

test("a personal drive, a non-workbook, stale rights or raw IDs cannot initiate a session", async t => {
  for (const [type, item] of [["personal", file], ["business", { ...file, name: "book.xlsm" }]] as const) {
    await t.test(type, async t => {
      const { grant, args, reader, calls, run } = await fixture(t, type, item);
      await assert.rejects(run(), { code: "invalid_arguments" });
      await assert.rejects(reader.read(grant, worksheet.op, { ...args, driveId }), { code: "invalid_arguments" });
      await assert.rejects(reader.read({ ...grant, rights: [sheets.right] }, worksheet.op, args), { code: "unavailable" });
      await assert.rejects(reader.read(grant, worksheet.op, args, "x".repeat(43)), { code: "invalid_cursor" });
      assert.equal(calls.length, 2);
    });
  }
});

test("a changed location, file type, version or content tag fails closed before release", async t => {
  const { calls, responses, run } = await fixture(t);
  const normal = [...responses];
  for (const patch of [{ parentReference: { driveId: "b!other", id: "folder" } }, { id: "other" },
    { remoteItem: {} }, { name: "moved.xlsx" }, { eTag: "v2" }, { file: null }, { cTag: undefined }]) {
    responses.splice(0, responses.length, () => Response.json({ ...meta, ...patch }));
    await assert.rejects(run(), { code: "provider_error" });
  }
  assert.ok(calls.every(req => req.method === "GET"));
  for (const patch of [{ cTag: "modified" }, { eTag: "v2" }]) {
    responses.push(...normal.slice(0, 4), () => Response.json({ ...meta, ...patch }));
    await assert.rejects(run(), { code: "provider_error" });
  }
});

test("invalid opens never reach workbook data and failed reads still close their session", async t => {
  const { calls, responses, run } = await fixture(t);
  const normal = [...responses];
  for (const invalid of [
    () => Response.json({ id: session, persistChanges: false }, { status: 202 }),
    () => Response.json({ id: "bad\r\n", persistChanges: false }, { status: 201 }),
    () => Response.redirect("https://example.invalid"),
  ]) {
    responses.splice(0, responses.length, ...normal.slice(0, 1), invalid);
    await assert.rejects(run(), { code: "provider_error" });
  }
  responses.push(...normal.slice(0, 1), () => Response.json({ id: session, persistChanges: true }, { status: 201 }),
    ...normal.slice(3, 4));
  await assert.rejects(run(), { code: "provider_error" });
  assert.ok(!calls.some(req => req.url.includes("/worksheets")));
  for (const read of [() => Response.json({ value: [], "@odata.nextLink": "https://example.invalid" }),
    () => Response.json({ value: [{ name: session }] }), () => new Response(null, { status: 500 })]) {
    responses.push(...normal.slice(0, 2), read, ...normal.slice(3, 4));
    await assert.rejects(run(), { code: "provider_error" });
    assert.equal(calls.at(-1)?.url, root + "/workbook/closeSession");
  }
  responses.push(...normal.slice(0, 3), () => Response.json({}));
  await assert.rejects(run(), { code: "provider_error" });
});

test("withdrawal stops the next physical workbook call, including cleanup", async t => {
  const { grant, calls, run } = await fixture(t);
  grant.recheck = () => { if (calls.length >= 4) throw Error("withdrawn"); };
  await assert.rejects(run(), /withdrawn/);
  assert.equal(calls.length, 4);
});

test("a workbook throttle cannot be bypassed to force session cleanup", async t => {
  const { responses, calls, run } = await fixture(t);
  responses[2] = () => new Response(null, { status: 429, headers: { "Retry-After": "60" } });
  await assert.rejects(run(), { code: "throttled" });
  await assert.rejects(run(), { code: "throttled" });
  assert.equal(calls.length, 5);
  assert.ok(calls.at(-1)?.url.includes("/worksheets?"));
});

function calculation(name: string, keys: readonly string[]) {
  return {
    ...worksheet, method: "POST", paging: "single", op: "excel.functions." + name, documentation: "workbook",
    path: "/me/drive/items/{driveItem-id}/workbook/functions/" + name,
    operationId: "v1.0:resources/workbook.md#POST /me/drive/items/{}/workbook/functions/" + name,
    sideEffectFree: "Evaluate only explicit scalar arguments in a non-persistent workbook session.",
    args: { ...worksheet.args, ...Object.fromEntries(keys.map(key => [key, "number"] as const)) },
    body: Object.fromEntries(keys.map(key => [key, key])),
    fields: { value: { nullable: "number" }, error: { nullable: "string" } },
    example: { driveId, driveItemId, ...Object.fromEntries(keys.map(key => [key, -3.5])) },
  } as const;
}
const absolute = calculation("abs", ["number"]);

test("reviewed Excel actions compile to exact full-arity POSTs with scoped helper evidence", () => {
  assert.equal(Object.keys(numericFunctions).length, 116);
  assert.ok(Object.isFrozen(numericFunctions));
  for (const [name, keys] of Object.entries(numericFunctions)) {
    assert.ok(Object.isFrozen(keys));
    const spec = calculation(name, keys);
    const { transport, plan, operation } = defineRead(spec);
    const step = plan(spec.example);
    assert.equal(step.url.href, root + "/workbook/functions/" + name);
    assert.equal(step.method, "POST");
    assert.equal(step.body, JSON.stringify(Object.fromEntries(keys.map(key => [key, -3.5]))));
    const proof = JSON.parse(transport.preconditions);
    assert.deepEqual(proof.body, spec.body);
    assert.equal(proof.workbookHelpers.length, 3);
    for (const helper of proof.workbookHelpers) {
      assert.equal(helper.consumer, spec.operationId);
      assert.equal(helper.authority, spec.op);
    }
    for (const key of keys) assert.ok(operation.js.includes(key + ":number"));
  }
});

test("unreviewed functions, argument substitutions and missing workbook guards fail at compilation", () => {
  for (const name of ["rand", "now", "vlookup", "decimal", "isOdd", "Abs", "constructor", "calculate"]) {
    assert.throws(() => defineRead(calculation(name, ["number"])));
  }
  for (const change of [
    { workbook: undefined }, { method: "GET" }, { version: "beta" }, { scope: "Files.Read" }, { paging: "page" },
    { path: absolute.path + "/abs" }, { op: "excel.functions.cos" }, { operationId: "drives.functions.abs" },
    { sideEffectFree: "execute" }, { documentation: "excel" }, { body: { number: "driveItemId" } },
    { args: { ...worksheet.args, number: "text" } }, { fields: { value: "number" } },
    { consumes: { ...absolute.consumes, driveId: { ...driveRule, from: ["other.drive"] } } },
    { consumes: { ...absolute.consumes, driveItemId: { ...absolute.consumes.driveItemId, from: ["other.item"] } } },
  ] as const) assert.throws(() => defineRead({ ...absolute, ...change }));
  assert.throws(() => defineRead(calculation("pmt", ["rate"])));
  assert.throws(() => defineRead(calculation("abs", ["number", "extra"])));
});

test("protected scalar calls reject formulas and ranges before any I/O and verify the file on release", async t => {
  const contract = defineRead(absolute);
  const { calls, responses, reader, grant, args } = await fixture(t, "business", file, contract);
  const run = (values: object) => reader.read(grant, absolute.op, { ...args, ...values });
  for (const number of [null, false, {}, [3], { address: "A1" }, "=1+1", "2", Infinity, NaN, 1e308, -1e308]) {
    await assert.rejects(run({ number }), { code: "invalid_arguments" });
  }
  await assert.rejects(run({}), { code: "invalid_arguments" });
  await assert.rejects(run({ number: 1, extra: 2 }), { code: "invalid_arguments" });
  await assert.rejects(run({ number: 1, driveItemId }), { code: "invalid_arguments" });
  await assert.rejects(reader.read({ ...grant, rights: [drive.right, entries.right, sheets.right] },
    absolute.op, { ...args, number: -3.5 }), { code: "unavailable" });
  assert.equal(calls.length, 2);
  responses[2] = () => Response.json({ value: 3.5, error: null, "@odata.context": "hidden",
    "@odata.type": "#microsoft.graph.workbookFunctionResult",
    "@odata.id": "/users('00000000-0000-0000-0000-000000000000')/drive/root/workbook/functions/abs()" });
  assert.deepEqual(await run({ number: -3.5 }), { complete: true, items: [{ value: 3.5, error: null }] });
  assert.deepEqual(calls.slice(2).map(req => [req.method, req.url, req.headers.get("Workbook-Session-Id")]), [
    ["GET", expected, null], ["POST", root + "/workbook/createSession", null],
    ["POST", root + "/workbook/functions/abs", session],
    ["POST", root + "/workbook/closeSession", session], ["GET", expected, null],
  ]);
  assert.equal(await calls[3]?.text(), '{"persistChanges":false}');
  assert.equal(await calls[4]?.text(), '{"number":-3.5}');
});

test("only a workbook function accepts the scalar error field and never returns provider text", async t => {
  const { calls, responses, reader, grant, args } = await fixture(t, "business", file, defineRead(absolute));
  const run = () => reader.read(grant, absolute.op, { ...args, number: -1 });
  const normal = [...responses];
  responses[2] = () => Response.json({ value: null, error: "provider content" });
  assert.deepEqual(await run(), { complete: true, items: [{ value: null, error: "calculation_failed" }] });
  await assert.rejects(graphObject(Response.json({ value: 2, error: null }), 200), { code: "provider_error" });
  responses.push(...normal.slice(0, 2), () => Response.json({ value: 2, error: null, "@odata.context": "x".repeat(4096) }),
    ...normal.slice(3, 4));
  await assert.rejects(run(), { code: "too_large" });
  for (const fields of [{ error: {} }, { value: "=1" }, { value: null }, { value: true }, { value: [1] },
    { "@odata.id": {} }, { "@odata.id": "x".repeat(2049) }, { "@odata.id": "x\n" }, { "@odata.type": "#other" },
    { error: "failed" }, { value: null, error: "a".repeat(257) }, { "@odata.nextLink": "next" }, { other: true }]) {
    responses.push(...normal.slice(0, 2), () => Response.json({ value: 1, error: null, ...fields }), ...normal.slice(3, 4));
    await assert.rejects(run(), { code: "provider_error" });
    assert.equal(calls.at(-1)?.url, root + "/workbook/closeSession");
  }
});

const sheetId = "{11111111-2222-3333-4444-555555555555}";
const worksheetList = defineRead({ ...worksheet, op: "excel.worksheets.list",
  produces: { field: "id", kind: "excel.worksheet" }, fields: { id: "bracedGuid" } });
const area = {
  ...worksheet, op: "excel.worksheet.range.get", documentation: "range-get", paging: "single",
  path: worksheet.path + "/{id|name}/range(address='{address}')",
  operationId: "v1.0:api/range-get.md#GET /me/drive/items/{}/workbook/worksheets/{}/range(address='<address>')",
  ids: { ...worksheet.ids, "id|name": "worksheetId" },
  args: { ...worksheet.args, worksheetId: "bracedGuid", address: "a1" },
  example: { ...worksheet.example, worksheetId: sheetId, address: "A1:B2" },
  consumes: { ...worksheet.consumes,
    worksheetId: { kind: "excel.worksheet", from: [worksheetList.operation.op], parents: ["driveId", "driveItemId"] } },
  fields: { address: "string", rowCount: "number", columnCount: "number", cellCount: "number", rowIndex: "number",
    columnIndex: "number", values: [["cell"]], text: [["string"]], formulas: [["cell"]], numberFormat: [["cell"]] },
} as const;
const grid = {
  address: "Sheet1!A1:B2", rowCount: 2, columnCount: 2, cellCount: 4, columnIndex: 0, rowIndex: 0,
  values: [[1, true], ["a", null]], text: [["1", "true"], ["a", ""]], formulas: [["=1", true], ["a", null]],
  numberFormat: [["General", "General"], ["General", "General"]],
};

test("range selects require a protected worksheet, bounded A1 rectangle and matching response geometry", () => {
  const contract = defineRead(area);
  for (const address of ["A1", "XFD1048576", "A1:AX50", "A1:A100"]) contract.plan({ ...area.example, address });
  for (const address of ["a1", "Sheet!A1", "A1')/delete", "$A$1", "A0", "A1:A101", "B2:A1", "A1:AX51",
    "XFE1", "A1048577", "A1:ZZ1", "R1C1", "=1", "A:A"]) {
    assert.throws(() => contract.plan({ ...area.example, address }), { code: "invalid_arguments" });
  }
  const step = contract.plan(area.example);
  assert.deepEqual(step.project({ ...grid, unused: "hidden" }), grid);
  for (const patch of [{ cellCount: 5 }, { address: "Sheet1!A2:B3" }, { columnIndex: 1 }, { formulas: [[]] },
    { values: [[{}, 3], [true, null]] }, { text: [[1, 2], [3, 4]] }, { numberFormat: null }]) {
    assert.throws(() => step.project({ ...grid, ...patch }), { code: "provider_error" });
  }
  assert.throws(() => step.project({ ...grid, address: "Sheet!A1:AX51" }), { code: "too_large" });
  for (const change of [{ op: "excel.worksheet.get" }, { path: area.path + "/formula" }, { consumes: worksheet.consumes },
    { fields: { ...area.fields, urls: "string" } }, { args: { ...area.args, address: "text" } }] as const) {
    assert.throws(() => defineRead({ ...area, ...change }));
  }
  assert.throws(() => defineRead({ ...worksheet, fields: { name: "cell" } }));
});

test("worksheet references bind to the same verified item version through a separate unsaved range session", async t => {
  const contract = defineRead(area);
  const { reader, grant, calls, responses, args, saved } = await fixture(t, "business", file, worksheetList, [contract]);
  const normal = [...responses];
  responses[2] = () => Response.json({ value: [{ id: sheetId }] });
  const worksheetId = (await reader.read(grant, worksheetList.operation.op, args)).items[0]?.id;
  const input = { ...args, worksheetId, address: "A1:B2" };
  const change = await reader.resolveChange(grant, area.consumes, { ...args, worksheetId });
  assert.ok(change.business.has("driveId"));
  assert.equal(change.workbooks.get("driveItemId"), workbookDigest(file));
  assert.equal(change.workbooks.get("worksheetId"), workbookDigest(file));
  assert.equal(change.args.worksheetId, sheetId);
  change.recheck();
  await assert.rejects(reader.read(grant, area.op, { ...input, worksheetId: sheetId }), { code: "invalid_arguments" });
  await assert.rejects(reader.read(grant, area.op, { ...input, address: "A1:A101" }), { code: "invalid_arguments" });
  assert.equal(calls.length, 7);
  responses.push(...normal.slice(0, 2), () => Response.json(grid), ...normal.slice(3));
  assert.deepEqual(await reader.read(grant, area.op, input), { items: [grid], complete: true });
  assert.equal(calls.length, 12);
  assert.equal(new URL(calls[9]?.url ?? "").pathname,
    "/v1.0/me/drive/items/book/workbook/worksheets/" + encodeURIComponent(sheetId) + "/range(address='A1:B2')");
  assert.equal(calls[9]?.headers.get("Workbook-Session-Id"), session);
  const key = String(args.driveItemId).slice(4).split(".")[0] ?? "";
  const record = JSON.parse(saved.get(key) ?? "");
  record.items[0].workbook = workbookDigest({ ...file, eTag: "version2" });
  saved.set(key, JSON.stringify(record));
  await assert.rejects(reader.read(grant, area.op, input), { code: "invalid_arguments" });
  assert.equal(calls.length, 12);
});

const nameList = {
  ...worksheet, op: "excel.names.list", path: "/me/drive/items/{driveItem-id}/workbook/names",
  documentation: "workbook-list-names", operationId: "v1.0:api/workbook-list-names.md#GET /me/drive/items/{}/workbook/names",
  fields: { name: "string", type: "string", scope: "string", visible: "boolean" },
  produces: { field: "name", kind: "excel.name", as: "nameRef" },
} as const;
const chartList = {
  ...worksheet, op: "excel.worksheet.charts.list", path: worksheet.path + "/{id|name}/charts",
  documentation: "worksheet-list-charts", operationId: "v1.0:api/worksheet-list-charts.md#GET /me/drive/items/{}/workbook/worksheets/{}/charts",
  ids: area.ids, args: { ...worksheet.args, worksheetId: "bracedGuid" }, example: { ...worksheet.example, worksheetId: sheetId },
  consumes: area.consumes, fields: { name: "string", height: "number", width: "number", left: "number", top: "number" },
  produces: { field: "name", kind: "excel.chart", as: "chartRef" },
} as const;
const named = { name: "Sales_9", type: "Range", scope: "Workbook", visible: true };
const chart = { name: "Chart 1", height: 10, width: 25, left: 20, top: 0 };

test("only workbook names and scoped chart labels can issue separate references", async t => {
  const names = defineRead(nameList);
  const charts = defineRead(chartList);
  assert.match(names.operation.result, /nameRef:string/);
  assert.match(charts.operation.result, /chartRef:string/);
  const { reader, grant, responses, args, calls } = await fixture(t, "business", file, names, [worksheetList, charts]);
  const normal = [...responses];
  responses[2] = () => Response.json({ value: [{ ...named, nameRef: "spoof", value: "hidden" }] });
  const item = (await reader.read(grant, nameList.op, args)).items[0];
  assert.match(String(item?.nameRef), /^ref_/);
  assert.deepEqual(item, { ...named, nameRef: item?.nameRef });
  assert.equal(new URL(calls[4]!.url).searchParams.get("$select"), "name,type,scope,visible");
  for (const row of [{ id: sheetId }, { ...chart, id: "private", chartRef: "spoof" }]) {
    responses.push(...normal.slice(0, 2), () => Response.json({ value: [row] }), ...normal.slice(3));
  }
  const worksheetId = (await reader.read(grant, worksheetList.operation.op, args)).items[0]?.id;
  const result = (await reader.read(grant, chartList.op, { ...args, worksheetId })).items[0];
  assert.match(String(result?.chartRef), /^ref_/);
  assert.deepEqual(result, { ...chart, chartRef: result?.chartRef });
  const consumes = { ...area.consumes, chartRef: { kind: "excel.chart", from: [chartList.op],
    parents: ["driveId", "driveItemId", "worksheetId"] } };
  const proof = await reader.resolveChange(grant, consumes, { ...args, worksheetId, chartRef: result?.chartRef });
  assert.equal(proof.args.chartRef, chart.name);
  assert.equal(proof.workbooks.get("chartRef"), workbookDigest(file));
  for (const wrong of [item?.nameRef, chart.name]) {
    await assert.rejects(reader.resolveChange(grant, consumes, { ...args, worksheetId, chartRef: wrong }), { code: "invalid_arguments" });
  }
  const project = names.plan(nameList.example).project;
  assert.throws(() => project({ ...named, scope: "Worksheet" }));
  for (const name of ["", ".", "..", "$count", "itemAt", "ADD", "A/B", "A\\B", "A%2FB", "x()", "x'", "a\n", "a".repeat(256)]) {
    assert.throws(() => project({ ...named, name }), { code: "provider_error" });
  }
  assert.throws(() => defineRead({ ...nameList, produces: chartList.produces }));
  assert.throws(() => defineRead({ ...chartList, fields: { ...chartList.fields, id: "string" } }));
  assert.throws(() => defineRead({ ...children, produces: { ...children.produces, as: "nameRef" } }));
});

const namedGet = {
  ...nameList, produces: undefined, op: "excel.name.get", path: nameList.path + "/{name}", paging: "single",
  documentation: "nameditem-get", operationId: "v1.0:api/nameditem-get.md#GET /me/drive/items/{}/workbook/names/{}",
  ids: { ...worksheet.ids, name: "nameRef" }, args: { ...worksheet.args, nameRef: "workbookName" },
  example: { ...worksheet.example, nameRef: named.name },
  consumes: { ...worksheet.consumes, nameRef: { kind: "excel.name", from: [nameList.op], parents: ["driveId", "driveItemId"] } },
} as const;
const chartGet = {
  ...chartList, produces: undefined, op: "excel.chart.get", path: chartList.path + "/{name}", paging: "single",
  documentation: "chart-get", operationId: "v1.0:api/chart-get.md#GET /me/drive/items/{}/workbook/worksheets/{}/charts/{}",
  ids: { ...chartList.ids, name: "chartRef" }, args: { ...chartList.args, chartRef: "workbookName" },
  example: { ...chartList.example, chartRef: chart.name },
  consumes: { ...area.consumes, chartRef: { kind: "excel.chart", from: [chartList.op],
    parents: ["driveId", "driveItemId", "worksheetId"] } },
} as const;

test("name and chart reads accept only the exact selector under the original workbook snapshot and sheet", async t => {
  const names = defineRead(nameList), charts = defineRead(chartList), getName = defineRead(namedGet), getChart = defineRead(chartGet);
  const { reader, grant, responses, args, calls, saved } =
    await fixture(t, "business", file, names, [charts, worksheetList, getName, getChart]);
  const normal = responses.splice(0);
  function reply(data: object) {
    responses.push(...normal.slice(0, 2), () => Response.json(data), ...normal.slice(3));
  }
  reply({ value: [named] });
  reply(named);
  const nameRef = (await reader.read(grant, nameList.op, args)).items[0]?.nameRef;
  assert.deepEqual((await reader.read(grant, namedGet.op, { ...args, nameRef })).items, [named]);
  reply({ value: [{ id: sheetId }, { id: sheetId.replace("1111", "2222") }] });
  const [first, other] = (await reader.read(grant, worksheetList.operation.op, args)).items;
  const worksheetId = first?.id;
  reply({ value: [chart] });
  const chartRef = (await reader.read(grant, chartList.op, { ...args, worksheetId })).items[0]?.chartRef;
  const input = { ...args, worksheetId, chartRef };
  reply(chart);
  assert.deepEqual((await reader.read(grant, chartGet.op, input)).items, [chart]);
  assert.ok(calls.at(-3)?.url.includes("/charts/Chart%201?"));
  const before = calls.length;
  for (const change of [{ worksheetId: other?.id }, { chartRef: nameRef }, { chartRef: "Chart 1" }]) {
    await assert.rejects(reader.read(grant, chartGet.op, { ...input, ...change }), { code: "invalid_arguments" });
  }
  const key = String(nameRef).slice(4).split(".")[0] ?? "";
  const old = JSON.parse(saved.get(key) ?? "");
  old.items[0].workbook = workbookDigest({ ...file, eTag: "changed" });
  saved.set(key, JSON.stringify(old));
  await assert.rejects(reader.read(grant, namedGet.op, { ...args, nameRef }), { code: "invalid_arguments" });
  assert.equal(calls.length, before);
  assert.throws(() => getName.plan(namedGet.example).project({ ...named, scope: "Worksheet" }));
  assert.throws(() => getChart.plan(chartGet.example).project({ ...chart, name: "Chart 2" }));
  assert.throws(() => defineRead({ ...chartGet, fields: { ...chartGet.fields, series: ["string"] } }));
  assert.throws(() => defineRead({ ...namedGet, consumes: worksheet.consumes }));
  assert.throws(() => defineRead({ ...namedGet, path: namedGet.path + "/delete" }));
});

test("comments require protected identifiers and plain text, replies never expose a raw ID", () => {
  const spec = {
    ...worksheet, op: "excel.comment.get", path: "/me/drive/items/{driveItem-id}/workbook/comments/{id}", paging: "single",
    documentation: "workbookcomment-get", operationId: "v1.0:api/workbookcomment-get.md#GET /me/drive/items/{}/workbook/comments/{}",
    skipSelect: true, ids: { ...worksheet.ids, id: "commentId" }, args: { ...worksheet.args, commentId: "bracedGuid" },
    example: { ...worksheet.example, commentId: sheetId },
    consumes: { ...worksheet.consumes, commentId: { kind: "excel.comment", from: ["excel.comments.list"],
      parents: ["driveId", "driveItemId"] } }, fields: { id: "bracedGuid", content: "string", contentType: "string" },
  } as const;
  const get = defineRead(spec).plan(spec.example);
  const replies = defineRead({ ...spec, op: "excel.comment.replies.list", path: spec.path + "/replies", paging: "page",
    documentation: "workbookcomment-list-replies", skipTop: true, fields: { content: "string", contentType: "string" },
    operationId: "v1.0:api/workbookcomment-list-replies.md#GET /me/drive/items/{}/workbook/comments/{}/replies" }).plan(spec.example);
  const row = { id: sheetId, content: "plain text", contentType: "plain" };
  assert.deepEqual(get.project(row), row);
  assert.deepEqual(replies.project(row), { content: row.content, contentType: "plain" });
  for (const step of [get, replies]) {
    assert.equal(step.url.search, "");
    assert.throws(() => step.project({ ...row, contentType: "html" }), { code: "provider_error" });
  }
  assert.throws(() => defineRead({ ...spec, consumes: worksheet.consumes }));
  assert.throws(() => get.project({ ...row, id: sheetId.replace("1111", "2222") }));
});

const taskId = "97A21473-8339-4BF0-BCB6-F55E4909FFB8";
const taskFields = { title: "string", createdDateTime: { nullable: "string" }, completedDateTime: { nullable: "string" },
  percentComplete: { nullable: "number" }, priority: { nullable: "number" } } as const;
const taskList = {
  ...worksheet, version: "beta", op: "excel.worksheet.tasks.list", documentation: "workbookworksheet-list-tasks",
  operationId: "beta:api/workbookworksheet-list-tasks.md#GET /me/drive/items/{}/workbook/worksheets/{}/tasks",
  path: worksheet.path + "/{worksheet-id}/tasks", ids: { ...worksheet.ids, "worksheet-id": "worksheetId" },
  args: { ...worksheet.args, worksheetId: "bracedGuid" }, example: { ...worksheet.example, worksheetId: sheetId },
  consumes: area.consumes, produces: { field: "id", kind: "excel.task" }, fields: { id: "guid", ...taskFields },
} as const;
const taskGet = {
  ...taskList, op: "excel.worksheet.task.get", documentation: "workbookdocumenttask-get", paging: "single",
  operationId: "beta:api/workbookdocumenttask-get.md#GET /me/drive/items/{}/workbook/worksheets/{}/tasks/{}",
  path: taskList.path + "/{task-id}", ids: { ...taskList.ids, "task-id": "taskId" },
  args: { ...taskList.args, taskId: "guid" }, example: { ...taskList.example, taskId }, produces: undefined,
  consumes: { ...taskList.consumes, taskId: { kind: "excel.task", from: [taskList.op],
    parents: ["driveId", "driveItemId", "worksheetId"] } },
} as const;
const taskData = { title: "Test", createdDateTime: null, completedDateTime: null, percentComplete: 50, priority: 2 };

test("worksheet tasks require the exact worksheet, version and beta-only session helpers", async t => {
  const list = defineRead(taskList), get = defineRead(taskGet);
  for (const read of [list, get]) {
    const helpers = JSON.parse(read.transport.preconditions).workbookHelpers;
    assert.equal(helpers.length, 3);
    for (const helper of helpers) {
      assert.equal(helper.version, "beta");
      assert.match(helper.operationId, /^beta:api\//);
    }
  }
  const { reader, grant, responses, args, calls } = await fixture(t, "business", file, worksheetList, [list, get]);
  const normal = responses.splice(0);
  function reply(data: object) {
    responses.push(...normal.slice(0, 2), () => Response.json(data), ...normal.slice(3));
  }
  reply({ value: [{ id: sheetId }, { id: sheetId.replace("1", "2") }] });
  const [sheet, other] = (await reader.read(grant, worksheetList.operation.op, args)).items;
  const input = { ...args, worksheetId: sheet?.id };
  const value = { id: taskId, ...taskData, assignees: [{ id: "hidden" }] };
  reply({ value: [value] });
  const id = (await reader.read(grant, taskList.op, input)).items[0]?.id;
  assert.match(String(id), /^ref_/);
  const before = calls.length;
  for (const bad of [{ taskId }, { taskId: id, worksheetId: other?.id }]) {
    await assert.rejects(reader.read(grant, taskGet.op, { ...input, ...bad }), { code: "invalid_arguments" });
  }
  assert.equal(calls.length, before);
  reply(value);
  const detail = await reader.read(grant, taskGet.op, { ...input, taskId: id });
  assert.deepEqual(detail.items, [{ id, ...taskData }]);
  for (const request of calls.slice(-10)) assert.equal(new URL(request.url).pathname.split("/")[1], "beta");
  assert.equal(calls.at(-3)?.headers.get("Workbook-Session-Id"), session);
  assert.equal(new URL(calls.at(-3)!.url).pathname,
    "/beta/me/drive/items/book/workbook/worksheets/" + encodeURIComponent(sheetId) + "/tasks/" + taskId);
  assert.throws(() => defineRead({ ...taskList, version: "v1.0" }));
  assert.throws(() => defineRead({ ...taskList, skipSelect: true }));
  assert.throws(() => defineRead({ ...taskGet, consumes: taskList.consumes }));
  assert.throws(() => defineRead({ ...worksheet, version: "beta" }));
});

test("the beta comment task projects task fields alone and never issues an independent task handle", () => {
  const spec = {
    ...worksheet, version: "beta", op: "excel.comment.task.get", documentation: "workbookdocumenttask-get", paging: "single",
    operationId: "beta:api/workbookdocumenttask-get.md#GET /me/drive/items/{}/workbook/comments/{}/task",
    path: "/me/drive/items/{driveItem-id}/workbook/comments/{comment-id}/task",
    ids: { ...worksheet.ids, "comment-id": "commentId" }, args: { ...worksheet.args, commentId: "bracedGuid" },
    example: { ...worksheet.example, commentId: sheetId }, fields: taskFields,
    consumes: { ...worksheet.consumes, commentId: { kind: "excel.comment", from: ["excel.comments.list"],
      parents: ["driveId", "driveItemId"] } },
  } as const;
  const plan = defineRead(spec).plan(spec.example);
  assert.deepEqual(plan.project({ ...taskData, id: taskId, content: "hidden" }), taskData);
  for (const change of [{ priority: 11 }, { percentComplete: 101 }, { priority: 0.5 }, { percentComplete: -1 }]) {
    assert.throws(() => plan.project({ ...taskData, ...change }), { code: "provider_error" });
  }
  assert.throws(() => defineRead({ ...spec, fields: taskList.fields, produces: taskList.produces }));
});

function logical(name: string, keys: readonly string[]) {
  const spec = calculation(name, keys);
  const flags = keys.filter(key => key === "logical" || key === "cumulative" || key === "noSwitch");
  const result = name === "not" || name === "isEven" || name === "isOdd" ? "boolean" : "number";
  return {
    ...spec, args: { ...spec.args, ...Object.fromEntries(flags.map(key => [key, "boolean"] as const)) },
    fields: { ...spec.fields, value: { nullable: result } },
    example: { ...spec.example, ...Object.fromEntries(flags.map(key => [key, false])) },
  } as const;
}

test("Boolean workbook signatures accept only their pinned scalar inputs and return type", () => {
  assert.equal(Object.keys(booleanFunctions).length, 18);
  assert.ok(Object.isFrozen(booleanFunctions));
  for (const [name, keys] of Object.entries(booleanFunctions)) {
    assert.ok(Object.isFrozen(keys));
    assert.ok(!Object.hasOwn(numericFunctions, name));
    const spec = logical(name, keys);
    const { plan, operation } = defineRead(spec);
    const step = plan(spec.example);
    assert.equal(step.url.href, root + "/workbook/functions/" + name);
    assert.equal(step.method, "POST");
    const body = JSON.parse(step.body!);
    assert.deepEqual(Object.keys(body), keys);
    for (const key of keys) {
      assert.ok(operation.js.includes(key + ":" + typeof body[key]));
      for (const bad of ["=TRUE()", {}, [], null, typeof body[key] === "boolean" ? 0 : false]) {
        assert.throws(() => plan({ ...spec.example, [key]: bad }), { code: "invalid_arguments" });
      }
      assert.throws(() => defineRead({ ...spec, args: { ...spec.args,
        [key]: typeof body[key] === "boolean" ? "number" : "boolean" } }));
    }
    const wrong = spec.fields.value.nullable === "boolean" ? "number" : "boolean";
    assert.throws(() => defineRead({ ...spec, fields: { ...spec.fields, value: { nullable: wrong } } }));
    assert.throws(() => defineRead({ ...spec, version: "beta" }));
  }
});

for (const [name, input, value] of [
  ["not", { logical: false }, true],
  ["isOdd", { number: 2 }, false],
  ["norm_S_Dist", { z: 0, cumulative: true }, 0.5],
] as const) {
  test("workbook session enforces the exact Boolean signature and result for " + name, async t => {
    const spec = logical(name, Object.keys(input));
    const { calls, responses, reader, grant, args } = await fixture(t, "business", file, defineRead(spec));
    const run = () => reader.read(grant, spec.op, { ...args, ...input });
    const normal = [...responses];
    responses[2] = () => Response.json({ value, error: null });
    assert.deepEqual((await run()).items, [{ value, error: null }]);
    assert.equal(calls[4]?.headers.get("Workbook-Session-Id"), session);
    assert.equal(await calls[4]?.text(), JSON.stringify(input));
    for (const bad of [typeof value === "boolean" ? 1 : true, "false", [value], null]) {
      responses.push(...normal.slice(0, 2), () => Response.json({ value: bad, error: null }), ...normal.slice(3, 4));
      await assert.rejects(run(), { code: "provider_error" });
      assert.equal(calls.at(-1)?.url, root + "/workbook/closeSession");
    }
  });
}

test("drive workbooks bind the complete session and bounded range to the same owner, file and worksheet", async t => {
  const [list, tables, sheet, table, range] = driveWorkbookSpecs().map(defineRead);
  assert(list && tables && sheet && table && range);
  const { reader, grant, args, calls, responses } = await fixture(t, "business", file, list, [tables, sheet, table, range]);
  const normal = responses.slice();
  responses[2] = () => Response.json({ value: [{ id: sheetId, name: "Sheet1", visibility: "Visible", position: 0 }] });
  const worksheetId = (await reader.read(grant, list.operation.op, args)).items[0]?.id;
  assert(worksheetId && worksheetId !== sheetId);
  const input = { ...args, worksheetId, address: "A1:B2" };
  for (const patch of [{ worksheetId: sheetId }, { driveId }, { address: "A1:B101" }, { address: "Sheet!A1" }]) {
    await assert.rejects(reader.read(grant, range.operation.op, { ...input, ...patch }), { code: "invalid_arguments" });
  }
  assert.equal(calls.length, 7);
  responses.push(...normal.slice(0, 2), () => Response.json(grid), ...normal.slice(3));
  assert.deepEqual((await reader.read(grant, range.operation.op, input)).items, [grid]);
  const base = "/v1.0/drives/b!local/items/book";
  for (const [offset, suffix] of [[2, "worksheets"], [7, "worksheets/" + encodeURIComponent(sheetId) +
    "/range(address='A1:B2')"]] as const) {
    assert.deepEqual(calls.slice(offset, offset + 5).map(r => new URL(r.url).pathname),
      [base, base + "/workbook/createSession", base + "/workbook/" + suffix, base + "/workbook/closeSession", base]);
    assert.equal(await calls[offset + 1]?.text(), '{"persistChanges":false}');
    assert.deepEqual(calls.slice(offset, offset + 5).map(r => r.headers.get("Workbook-Session-Id")), [null, null, session, session, null]);
  }
  responses.push(() => Response.json({ ...meta, parentReference: { ...meta.parentReference, driveId: "b!other" } }));
  await assert.rejects(reader.read(grant, range.operation.op, input), { code: "provider_error" });
  assert.equal(calls.length, 13);
});

test("drive-specific workbook descriptors reject scope, selector, issuer and field substitutions", () => {
  for (const spec of driveWorkbookSpecs()) {
    const helpers = JSON.parse(defineRead(spec).transport.preconditions).workbookHelpers;
    assert.deepEqual(helpers.map((h: {operationId:string}) => h.operationId), ["drives.GetItems",
      "drives.drive.items.driveItem.workbook.createSession", "drives.drive.items.driveItem.workbook.closeSession"]);
    for (const patch of [{ scope: "Files.Read" }, { version: "beta" as const }, { fields: { name: "string" } as const },
      { path: spec.path.replace("/drives/{drive-id}", "/me/drive") }, { consumes: { ...spec.consumes,
        driveId: { kind: "files.drive", from: ["files.teams.libraries"] } } }]) {
      assert.throws(() => defineRead({ ...spec, ...patch }));
    }
  }
});

function typed(name: string) {
  const text = Object.hasOwn(textFunctions, name) ? textFunctions[name] : undefined;
  const keys = text?.keys ?? dateFunctions[name] ?? [];
  const leaf = (key: string) => text ? text.text.includes(key) ? "text" : "number" :
    key === "calcMethod" || key === "method" ? "boolean" : "number";
  const local = (key: string) => name === "days360" && key === "method" ? "european" : key;
  const sample = { text: "Ab", number: 2, boolean: false } as const;
  return {
    ...calculation(name, []), keys, leaf, local,
    args: { ...worksheet.args, ...Object.fromEntries(keys.map(key => [local(key), leaf(key)] as const)) },
    body: Object.fromEntries(keys.map(key => [key, local(key)])),
    fields: { value: { nullable: text ? text.result === "text" ? "string" : text.result : "number" }, error: { nullable: "string" } },
    example: { driveId, driveItemId, ...Object.fromEntries(keys.map(key => [local(key), sample[leaf(key)]])) },
  } as const;
}
function contract(name: string) {
  const { keys: _keys, leaf: _leaf, local: _local, ...spec } = typed(name);
  return spec;
}

test("date and text workbook signatures accept only their pinned typed inputs and return type", () => {
  assert.equal(Object.keys(dateFunctions).length, 44);
  assert.equal(Object.keys(textFunctions).length, 54);
  assert.ok(Object.isFrozen(dateFunctions) && Object.isFrozen(textFunctions));
  const names = [...Object.keys(dateFunctions), ...Object.keys(textFunctions)];
  assert.equal(new Set(names).size, 98);
  for (const name of names) {
    assert.ok(!Object.hasOwn(numericFunctions, name) && !Object.hasOwn(booleanFunctions, name));
    const { keys, leaf, local } = typed(name);
    const spec = contract(name);
    const { plan, operation } = defineRead(spec);
    const step = plan(spec.example);
    assert.equal(step.url.href, root + "/workbook/functions/" + name);
    assert.equal(step.method, "POST");
    const sent = JSON.parse(step.body!);
    assert.deepEqual(Object.keys(sent), keys);
    for (const key of keys) {
      const type = leaf(key);
      assert.ok(operation.js.includes(local(key) + ":" + typeof sent[key]));
      for (const bad of [{}, [], null, "", "x".repeat(257), "a\u0000b", type === "boolean" ? 0 : false, type === "text" ? 1 : "1"]) {
        assert.throws(() => plan({ ...spec.example, [local(key)]: bad }), { code: "invalid_arguments" });
      }
      for (const other of ["text", "number", "boolean"] as const) {
        if (other !== type) assert.throws(() => defineRead({ ...spec, args: { ...spec.args, [local(key)]: other } }));
      }
    }
    for (const other of ["string", "number", "boolean"] as const) {
      if (other !== spec.fields.value.nullable) {
        assert.throws(() => defineRead({ ...spec, fields: { ...spec.fields, value: { nullable: other } } }));
      }
    }
    assert.throws(() => defineRead({ ...spec, version: "beta" }));
    assert.throws(() => defineRead({ ...spec, body: Object.fromEntries(Object.entries(spec.body).slice(1)) }));
  }
});

test("only the days360 flag is renamed, to a single fixed public argument", () => {
  const spec = contract("days360");
  assert.deepEqual(spec.body, { startDate: "startDate", endDate: "endDate", method: "european" });
  assert.equal(defineRead(spec).plan({ ...spec.example, european: true }).body, '{"startDate":2,"endDate":2,"method":true}');
  const { european: _european, ...rest } = spec.args as Record<string, string>;
  for (const change of [
    { args: { ...rest, method: "boolean" }, body: { ...spec.body, method: "method" } },
    { args: { ...rest, us: "boolean" }, body: { ...spec.body, method: "us" } },
    { args: { ...spec.args, european: "number" } },
    { body: { startDate: "startDate", endDate: "european", method: "endDate" } },
    { body: { startDate: "startDate", endDate: "endDate", european: "european" } },
  ]) assert.throws(() => defineRead({ ...spec, ...change } as typeof spec));
  const other = contract("accrInt");
  const { calcMethod: _calcMethod, ...plain } = other.args as Record<string, string>;
  assert.throws(() => defineRead({ ...other, args: { ...plain, european: "boolean" },
    body: { ...other.body, calcMethod: "european" } } as unknown as typeof other));
  const upper = contract("upper");
  assert.throws(() => defineRead({ ...upper, args: { ...worksheet.args, european: "text" }, body: { text: "european" } } as typeof upper));
});

for (const [name, input, sent, value, wrong] of [
  ["upper", { text: "Ab" }, { text: "Ab" }, "AB", [1, true, ["AB"], null, "x".repeat(1025), "a\nb", "a\ud800"]],
  ["left", { text: "Ab", numChars: 5 }, { text: "Ab", numChars: 5 }, "", [0, false, {}]],
  ["dec2Hex", { number: 255, places: 4 }, { number: 255, places: 4 }, "00FF", [255, "a\u007f"]],
  ["len", { text: "Ab" }, { text: "Ab" }, 2, ["2", true, null]],
  ["exact", { text1: "a", text2: "A" }, { text1: "a", text2: "A" }, false, [0, "false", null]],
  ["edate", { startDate: 45000, months: 1 }, { startDate: 45000, months: 1 }, 45031, ["45031", true, null]],
  ["days360", { startDate: 1, endDate: 31, european: true }, { startDate: 1, endDate: 31, method: true }, 30, ["30", false]],
] as const) {
  test("workbook session enforces the exact typed signature and result for " + name, async t => {
    const spec = contract(name);
    const { calls, responses, reader, grant, args } = await fixture(t, "business", file, defineRead(spec));
    const run = (values: object = input) => reader.read(grant, spec.op, { ...args, ...values });
    const normal = [...responses];
    responses[2] = () => Response.json({ value, error: null });
    assert.deepEqual((await run()).items, [{ value, error: null }]);
    assert.equal(calls[4]?.headers.get("Workbook-Session-Id"), session);
    assert.equal(await calls[4]?.text(), JSON.stringify(sent));
    responses.push(...normal.slice(0, 2), () => Response.json({ value: null, error: "#VALUE!" }), ...normal.slice(3));
    assert.deepEqual((await run()).items, [{ value: null, error: "calculation_failed" }]);
    for (const bad of wrong) {
      responses.push(...normal.slice(0, 2), () => Response.json({ value: bad, error: null }), ...normal.slice(3, 4));
      await assert.rejects(run(), { code: "provider_error" });
      assert.equal(calls.at(-1)?.url, root + "/workbook/closeSession");
    }
    const count = calls.length;
    for (const [key, given] of Object.entries(input)) {
      const bad = typeof given === "string" ? ["=1+1", "+1", "-1", "@a", " =1", "　=1", "＝1", "＋1", "－1", "＠a", ""] :
        typeof given === "boolean" ? [0, "true", null] : ["1", true, null, Infinity];
      for (const item of bad) await assert.rejects(run({ ...input, [key]: item }), { code: "invalid_arguments" });
    }
    await assert.rejects(run({ ...input, extra: 1 }), { code: "invalid_arguments" });
    if (name === "days360") await assert.rejects(run({ startDate: 1, endDate: 31, method: true }), { code: "invalid_arguments" });
    assert.equal(calls.length, count);
  });
}
