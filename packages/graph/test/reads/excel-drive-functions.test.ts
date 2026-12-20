import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { booleanFunctions } from "../../src/boolean-functions.ts";
import { defineRead, type ReadContract, type ReadSpec } from "../../src/contracts.ts";
import { dateFunctions } from "../../src/date-functions.ts";
import { exampleDriveId as drive } from "../../src/drive-example.ts";
import { numericFunctions } from "../../src/numeric-functions.ts";
import { driveCalculations } from "../../src/reads/excel-drive-functions.ts";
import { booleanCalculations, calculations, calculatorSpec, dateCalculations, dayCountSignature, textCalculations,
  type Family, type Place } from "../../src/reads/excel.ts";
import { listDrives, rootChildren } from "../../src/reads/files.ts";
import { evidenceReads, extraReads } from "../../src/registry.ts";
import { textFunctions } from "../../src/text-functions.ts";
import { MailReader, type GraphGrant } from "../../src/transport.ts";
import { driveDisclosure, driveItem, drivePlace } from "../../src/workbook-drive.ts";

// The held calculators by drive. Every expectation here is derived from the four function tables and from literal
// route text, never from the descriptors under test.
type Kind = "number" | "boolean" | "text";
type Row = { name: string; keys: readonly string[]; kind: (key: string) => Kind; value: "number" | "boolean" | "string"; topic: string };
const flags = ["cumulative", "noSwitch", "logical"];
const rows: Row[] = [
  ...Object.entries(numericFunctions).map(([name, keys]): Row =>
    ({ name, keys, kind: () => "number", value: "number", topic: "excel.functions" })),
  ...Object.entries(booleanFunctions).map(([name, keys]): Row => ({ name, keys, kind: key => flags.includes(key) ? "boolean" : "number",
    value: ["isEven", "isOdd", "not"].includes(name) ? "boolean" : "number", topic: "excel.functions" })),
  ...Object.entries(dateFunctions).filter(([name]) => name !== "days360").map(([name, keys]): Row => ({ name, keys,
    kind: key => key === "calcMethod" ? "boolean" : "number", value: "number", topic: "excel.functions.dates" })),
  ...Object.entries(textFunctions).map(([name, pin]): Row => ({ name, keys: pin.keys,
    kind: key => pin.text.includes(key) ? "text" : "number", value: pin.result === "text" ? "string" : pin.result,
    topic: "excel.functions.text" })),
];
const typed = { number: "number", boolean: "boolean", text: "string" } as const;
const given = (kind: Kind, position: number) => kind === "text" ? "T" + position : kind === "boolean" ? position % 2 === 0 : position + 0.5;
const valuesOf = (row: Row) => Object.fromEntries(row.keys.map((key, position) => [key, given(row.kind(key), position)]));
const answer = (row: Row, index: number) => row.value === "string" ? row.name + " é 文字 1,5" : row.value === "boolean" ? index % 2 === 0 : index + 0.25;
const refused: Record<Kind, unknown[]> = {
  number: [true, false, "1", "=1+1", "A1", null, [1], { address: "A1" }, Infinity, NaN, 1e308, undefined],
  boolean: [1, 0, "true", "TRUE", null, [true], { value: true }, undefined],
  text: [1, true, "", "x".repeat(257), "a\u0000b", "a\nb", "\ud800", null, ["a"], { text: "a" }, undefined],
};

const held = driveCalculations.map(defineRead);
const own = new Map([...calculations, ...booleanCalculations, ...dateCalculations, ...textCalculations].map(read => [read.operation.op, read]));
const book = "01ABCDEF";
const args = { driveId: drive, driveItemId: book };
const oid = "11111111-2222-4333-8444-555555555555";
const origin = "https://graph.microsoft.com";
const base = "/v1.0/drives/" + drive + "/items/" + book;
const route = "/drives/{drive-id}/items/{driveItem-id}";
const mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const file = { id: book, name: "Budget.xlsx", size: 10, file: { mimeType: mime }, parentReference: { driveId: drive, id: "01ROOT" },
  eTag: "\"{1},1\"" };
const meta = { ...file, cTag: "\"c:{1},1\"" };
const session = "cluster=A.session=opaque";
const closing = " This requires Files.ReadWrite, which also permits file changes. The workbook is opened in a temporary session" +
  " that never saves. It is closed afterwards or left to expire.";
const producers = { driveId: { kind: "files.drive", from: ["files.drives.list"] }, driveItemId: { kind: "files.driveItem",
  from: ["files.drive.root.children.list", "files.drive.item.children.list"], parents: ["driveId"] } };
const reply = (name: string, value: unknown, more: Record<string, unknown> = {}) => () => Response.json({
  "@odata.context": origin + "/v1.0/$metadata#workbookFunctionResult", "@odata.type": "#microsoft.graph.workbookFunctionResult",
  "@odata.id": "/drives('" + drive + "')/items('" + book + "')/workbook/functions/" + name + "()", error: null, value, ...more });

async function fixture(t: TestContext, driveType = "business", listed: Record<string, unknown> = file) {
  const db = new DatabaseSync(":memory:"); t.after(() => db.close());
  const saved = new Map<string, string>(); const calls: Request[] = [];
  const all: readonly ReadContract[] = [listDrives, rootChildren, ...held];
  const reader = new MailReader(() => ({
    async get(_, key) { return saved.get(key); },
    async put(_, value, _expires, verify) { verify(); const key = String(saved.size + 1).padStart(43, "x"); saved.set(key, value); return key; },
  }), { exec(query, ...params) { return db.prepare(query).all(...params); } }, all);
  const grant: GraphGrant = { identity: { tid: "tenant", oid }, clientId: "app", lineage: "first", generation: 1,
    revision: 1, rev: "current", policyVersion: "v1", rights: all.map(c => c.right), recheck() {},
    async dispatch(_id, prepare) { const start = prepare("synthetic"); this.recheck(); const result = await start(); this.recheck(); return result; } };
  const responses: (() => Response)[] = [
    () => Response.json({ value: [{ id: drive, name: "OneDrive", driveType, owner: { user: { id: oid } } }] }),
    () => Response.json({ value: [listed] })];
  t.mock.method(globalThis, "fetch", async (req: Request) => { calls.push(req); return responses.shift()?.() ?? new Response(null, { status: 500 }); });
  const driveId = (await reader.read(grant, listDrives.operation.op, {})).items[0]?.id;
  const driveItemId = (await reader.read(grant, rootChildren.operation.op, { driveId })).items[0]?.id;
  const around = (read: () => Response, after: Record<string, unknown> = meta) => responses.splice(0, responses.length,
    () => Response.json(meta), () => Response.json({ id: session, persistChanges: false }, { status: 201 }), read,
    () => new Response(null, { status: 204 }), () => Response.json(after));
  return { reader, grant, calls, saved, around, refs: { driveId, driveItemId } };
}
const paths = (calls: Request[], from: number) => calls.slice(from).map(req => [req.method, new URL(req.url).pathname,
  req.headers.get("Workbook-Session-Id")]);
const wire = (name: string) => [["GET", base, null], ["POST", base + "/workbook/createSession", null],
  ["POST", base + "/workbook/functions/" + name, session], ["POST", base + "/workbook/closeSession", session], ["GET", base, null]];

test("the held drive calculators are exactly the 231 reviewed signatures on the supplied-drive route", () => {
  assert.deepEqual(held.map(read => read.operation.op), rows.map(row => "excel.drive.functions." + row.name));
  assert.equal(held.length, 231);
  assert.ok(Object.isFrozen(driveCalculations) && driveCalculations.every(Object.isFrozen));
  for (const [index, read] of held.entries()) {
    const row = rows[index]!;
    const { operation, right, transport } = read;
    const path = route + "/workbook/functions/" + row.name;
    const action = "drives.drive.items.driveItem.workbook.functions." + row.name;
    assert.deepEqual([transport.method, transport.version, transport.target, transport.effect, transport.paging, transport.scope,
      transport.path, transport.operationId, transport.documentation, transport.authority, transport.projection,
      transport.sideEffectFree], ["POST", "v1.0", "drives", "read", "single", "Files.ReadWrite", path, action, "workbook", operation.op,
      JSON.stringify({ value: { nullable: row.value }, error: { nullable: "string" } }),
      "Evaluate only explicit scalar arguments in a non-persistent workbook session."], row.name);
    const helper = (operationId: string, method: string, tail: string, documentation: string, body: unknown) =>
      ({ consumer: action, authority: operation.op, scope: "Files.ReadWrite", version: "v1.0", operationId, method, path: route + tail,
        documentation, body });
    assert.deepEqual(JSON.parse(transport.preconditions), {
      args: { driveId: "driveId", driveItemId: "driveItemId", ...Object.fromEntries(row.keys.map(key => [key, row.kind(key)])) },
      ids: { "drive-id": "driveId", "driveItem-id": "driveItemId" }, consumes: producers,
      body: Object.fromEntries(row.keys.map(key => [key, key])),
      workbookHelpers: [helper("drives.GetItems", "GET", "", "driveitem-get", null),
        helper("drives.drive.items.driveItem.workbook.createSession", "POST", "/workbook/createSession", "workbook-createsession",
          { persistChanges: false }),
        helper("drives.drive.items.driveItem.workbook.closeSession", "POST", "/workbook/closeSession", "workbook-closesession", null)],
    }, row.name);
    assert.deepEqual([right.id, right.effect, right.scopes, right.requiresAny], [operation.op, "read", ["Files.ReadWrite"],
      [["files.drives.list"], ["files.drive.root.children.list", "files.drive.item.children.list"]]]);
    assert.ok(right.description.endsWith(closing) && right.description.includes("file list of your own business drive"), row.name);
    assert.deepEqual([operation.topic, operation.source, operation.effect, operation.label], [row.topic, "Excel", "read",
      { en: "Calculate " + row.name + " with a workbook from the file list",
        es: "Calcular " + row.name + " con un libro de la lista de archivos", ja: "ファイル一覧から選んだブックで " + row.name + " を計算" }]);
    assert.equal(operation.js, JSON.stringify(operation.op) + "(args:{driveId:string,driveItemId:string," +
      row.keys.map(key => key + ":" + typed[row.kind(key)]).join(",") + "}):Promise<{items:{value:" + row.value +
      "|null,error:string|null}[],complete:boolean}>");
    assert.deepEqual(operation.args.required, ["driveId", "driveItemId", ...row.keys]);
    assert.equal(operation.args.additionalProperties, false);
    // The default-drive calculator of the same function takes the same arguments and returns the same result, and
    // it is a separate right with separate limits.
    const twin = own.get("excel.functions." + row.name);
    assert.ok(twin, row.name);
    assert.deepEqual([operation.args, operation.result], [twin.operation.args, twin.operation.result]);
    assert.ok(right.id !== twin.right.id && right.limits !== twin.right.limits && transport.path !== twin.transport.path);
  }
  assert.equal(new Set(held.map(read => read.right.limits)).size, 231);
});

test("no registry offers a drive calculator and days360 has no drive descriptor", () => {
  assert.deepEqual([...evidenceReads, ...extraReads].filter(read => read.operation.op.startsWith("excel.drive.functions.")), []);
  assert.ok("days360" in dateFunctions && !rows.some(row => row.name === "days360"));
  assert.ok(!driveCalculations.some(spec => /days360/i.test(spec.op + spec.path + spec.operationId)));
});

test("every drive calculator plans one POST of its typed values and refuses any other value or key", () => {
  for (const [index, read] of held.entries()) {
    const row = rows[index]!;
    const values = valuesOf(row);
    const step = read.plan({ ...args, ...values });
    assert.deepEqual([step.url.href, step.method, step.single, step.body],
      [origin + base + "/workbook/functions/" + row.name, "POST", true, JSON.stringify(values)], row.name);
    for (const key of row.keys) for (const bad of refused[row.kind(key)]) {
      assert.throws(() => read.plan({ ...args, ...values, [key]: bad }), { message: "invalid_arguments" }, row.name + " " + key + " " + String(bad));
    }
    for (const extra of [{ extra: true }, { address: "A1" }, { formula: "=TRUE()" }, { sessionId: "cluster=A" }, { persistChanges: true }]) {
      assert.throws(() => read.plan({ ...args, ...values, ...extra }), { message: "invalid_arguments" }, row.name);
    }
    assert.throws(() => read.plan({ ...values, driveItemId: book }), { message: "invalid_arguments" });
    assert.throws(() => read.plan({ ...values, driveId: drive }), { message: "invalid_arguments" });
  }
});

test("every drive calculator posts only its values in one unsaved session on the listed file and returns one typed value", async t => {
  const { reader, grant, calls, saved, around, refs } = await fixture(t);
  const wrong = { string: 1, boolean: "TRUE", number: "1" };
  for (const [index, read] of held.entries()) {
    const row = rows[index]!;
    const values = valuesOf(row);
    const from = calls.length;
    around(reply(row.name, answer(row, index)));
    const result = await reader.read(grant, read.operation.op, { ...refs, ...values });
    assert.deepEqual(result, { complete: true, items: [{ value: answer(row, index), error: null }] }, row.name);
    assert.doesNotMatch(JSON.stringify(result), /odata|drives|functions\//);
    assert.deepEqual(paths(calls, from), wire(row.name), row.name);
    assert.deepEqual([calls[from]?.url, calls[from + 4]?.url], [check, check]);
    assert.deepEqual([await calls[from + 1]?.text(), await calls[from + 2]?.text(), await calls[from + 3]?.text()],
      ["{\"persistChanges\":false}", JSON.stringify(values), ""]);
    around(reply(row.name, wrong[row.value]));
    await assert.rejects(reader.read(grant, read.operation.op, { ...refs, ...values }), { code: "provider_error" }, row.name);
    assert.deepEqual(paths(calls, from + 5).slice(0, 4), wire(row.name).slice(0, 4), row.name);
  }
  assert.ok(calls.every(req => !req.headers.has("Prefer") && req.redirect === "manual" && new URL(req.url).origin === origin));
  assert.doesNotMatch([...saved.values()].join(), /opaque|c:\{1\}|Budget\.xlsx|01ROOT/);
});
const check = origin + base + "?%24select=id%2Cname%2Cfile%2Cfolder%2CremoteItem%2CparentReference%2CeTag%2Cpackage%2CcTag";

test("a drive calculator needs its own right, a listed business .xlsx and typed references before any session opens", async t => {
  const op = "excel.drive.functions.abs";
  const cases = [["personal", file], ["business", { ...file, name: "Budget.xlsm" }], ["business", { ...file, name: "Budget.csv",
    file: { mimeType: "text/csv" } }]] as const;
  for (const [type, listed] of cases) {
    await t.test(type + " " + listed.name, async t => {
      const { reader, grant, calls, refs } = await fixture(t, type, listed);
      await assert.rejects(reader.read(grant, op, { ...refs, number: 1 }), { code: "invalid_arguments" });
      assert.equal(calls.length, 2);
    });
  }
  const { reader, grant, calls, refs } = await fixture(t);
  for (const bad of [{ ...args, number: 1 }, { ...refs, driveItemId: book, number: 1 }, { ...refs, driveId: drive, number: 1 },
    { ...refs, driveItemId: refs.driveId, number: 1 }, { driveId: refs.driveItemId, driveItemId: refs.driveItemId, number: 1 },
    { ...refs }, { ...refs, number: "1" }, { ...refs, number: "=A1" }, { ...refs, number: 1, address: "A1" },
    { ...refs, number: 1, sessionId: session }, { ...refs, number: 1e308 }]) {
    await assert.rejects(reader.read(grant, op, bad), { code: "invalid_arguments" }, JSON.stringify(bad));
  }
  for (const text of ["=1+1", "=SUM(A1:A9)", "+1", "-1", "@SUM(A1)", "  =A1", "＝A1", "＋1", "－1", "＠A1", "=cmd|' /C calc'!A0"]) {
    await assert.rejects(reader.read(grant, "excel.drive.functions.arabic", { ...refs, text }), { code: "invalid_arguments" }, text);
    await assert.rejects(reader.read(grant, "excel.drive.functions.replace",
      { ...refs, oldText: "plain", startNum: 1, numChars: 1, newText: text }), { code: "invalid_arguments" }, text);
  }
  const files = [listDrives.right, rootChildren.right];
  const twin = own.get("excel.functions.abs")!.right;
  const other = held.find(read => read.operation.op === "excel.drive.functions.cos")!.right;
  for (const rights of [files, [...files, twin], [...files, other], [held[0]!.right]]) {
    await assert.rejects(reader.read({ ...grant, rights }, op, { ...refs, number: 1 }), { code: "unavailable" });
  }
  await assert.rejects(reader.read(grant, op, { ...refs, number: 1 }, "x".repeat(43)), { code: "invalid_cursor" });
  assert.equal(calls.length, 2);
});

test("a failed, oversized, continued, changed or throttled drive calculation returns no provider text and is never retried", async t => {
  const { reader, grant, calls, around, refs } = await fixture(t);
  const run = () => reader.read(grant, "excel.drive.functions.abs", { ...refs, number: -1 });
  around(reply("abs", null, { error: "#NUM! in Sheet1!$A$1" }));
  assert.deepEqual(await run(), { complete: true, items: [{ value: null, error: "calculation_failed" }] });
  let from = calls.length;
  around(reply("abs", 1, { "@odata.context": "x".repeat(4096) }));
  await assert.rejects(run(), { code: "too_large" });
  assert.deepEqual(paths(calls, from).slice(0, 4), wire("abs").slice(0, 4));
  for (const fields of [{ "@odata.nextLink": origin + base + "/workbook/functions/abs?$skip=1" }, { value: "=1+1" }, { value: [[1]] },
    { value: null }, { error: {} }, { address: "Sheet1!A1" }, { formulas: [["=1"]] }, { "@odata.type": "#microsoft.graph.workbookRange" },
    { "@odata.id": "" }, { "@odata.id": "x".repeat(2049) }, { "@odata.etag": "W/\"1\"" }]) {
    from = calls.length;
    around(reply("abs", 1, fields));
    await assert.rejects(run(), { code: "provider_error" }, JSON.stringify(fields));
    assert.deepEqual(paths(calls, from).slice(0, 4), wire("abs").slice(0, 4));
  }
  for (const patch of [{ eTag: "\"{1},2\"" }, { cTag: "\"c:{1},2\"" }, { name: "Renamed.xlsx" },
    { parentReference: { driveId: "b!other", id: "01ROOT" } }, { id: "01OTHER" }]) {
    from = calls.length;
    around(reply("abs", 1), { ...meta, ...patch });
    await assert.rejects(run(), { code: "provider_error" }, JSON.stringify(patch));
    assert.deepEqual(paths(calls, from), wire("abs"));
  }
  from = calls.length;
  around(() => new Response(null, { status: 429, headers: { "Retry-After": "1" } }));
  await assert.rejects(run(), { code: "throttled" });
  assert.equal(calls.slice(from).filter(req => req.url.endsWith("/workbook/functions/abs")).length, 1);
  const quiet = calls.length;
  await assert.rejects(run(), { code: "throttled" });
  assert.equal(calls.length, quiet);
});

test("a drive calculator descriptor refuses another scope, route, name, binding, type or an unreviewed function", () => {
  const spec = driveCalculations[0]!;
  const next = driveCalculations[1]!;
  assert.equal(spec.op, "excel.drive.functions.abs");
  assert.doesNotThrow(() => defineRead({ ...spec }));
  const patches: Partial<ReadSpec>[] = [{ scope: "Files.Read" }, { scope: "Files.ReadWrite.All" }, { version: "beta" }, { target: "me" },
    { method: "GET" }, { effect: "write" as ReadSpec["effect"] }, { paging: "page" }, { source: "Files" as ReadSpec["source"] },
    { path: "/me/drive/items/{driveItem-id}/workbook/functions/abs" }, { path: next.path }, { op: next.op },
    { operationId: next.operationId }, { op: "excel.functions.abs" },
    { operationId: "v1.0:resources/workbook.md#POST /me/drive/items/{}/workbook/functions/abs" }, { documentation: "workbook-createsession" },
    { topic: "excel.workbook" }, { description: spec.description.slice(0, -closing.length) },
    { description: spec.description.replace("Files.ReadWrite", "Files.Read") }, { sideEffectFree: "Evaluate a formula." },
    { consumes: { ...producers, driveItemId: { ...producers.driveItemId, from: ["files.search"] } } as ReadSpec["consumes"] },
    { consumes: { driveItemId: producers.driveItemId } as ReadSpec["consumes"] }, { ids: { "driveItem-id": "driveItemId" } },
    { produces: { field: "value", kind: "excel.name" } as ReadSpec["produces"] },
    { args: { ...spec.args, number: "text" } as ReadSpec["args"] }, { args: { ...spec.args, formula: "text" } as ReadSpec["args"] },
    { body: { number: "number", formula: "number" } }, { body: {} },
    { fields: { value: { nullable: "string" }, error: { nullable: "string" } } },
    { fields: { value: { nullable: "number" }, error: { nullable: "string" }, address: "string" } as ReadSpec["fields"] }];
  for (const patch of patches) assert.throws(() => defineRead({ ...spec, ...patch } as ReadSpec), JSON.stringify(patch));

  // The module keeps its place private, so the same place is written out here to build descriptors it never exports.
  const place: Place = {
    base: { source: "Excel", revision: "1", scope: "Files.ReadWrite", target: "drives", effect: "read", version: "v1.0", workbook: true,
      ...drivePlace },
    path: driveItem + "/workbook/functions/", op: "excel.drive.functions.", operationId: "drives.drive.items.driveItem.workbook.functions.",
    host: "An Excel workbook picked from the file list of your own business drive", disclosure: driveDisclosure,
    label: name => ({ en: "Calculate " + name + " with a workbook from the file list",
      es: "Calcular " + name + " con un libro de la lista de archivos", ja: "ファイル一覧から選んだブックで " + name + " を計算" }),
  };
  const numbers: Family = { input: () => "number", result: () => "number", given: "numbers", carried: "numbers" };
  assert.deepEqual(calculatorSpec("abs", ["number"], numbers, place), { ...spec });
  assert.equal(driveDisclosure, closing);
  for (const [name, keys] of [["vlookup", ["lookupValue", "tableArray", "colIndexNum"]], ["rept", ["text", "numberTimes"]],
    ["now", []], ["sum", ["values"]], ["Abs", ["number"]], ["abs/..", ["number"]]] as const) {
    assert.throws(() => defineRead(calculatorSpec(name, keys, numbers, place)), name);
  }
  // days360 is reviewed on the default drive only. Its descriptor by drive is refused, with or without its renamed argument.
  assert.equal(dayCountSignature[0], "days360");
  assert.throws(() => defineRead(calculatorSpec(...dayCountSignature, place)), { message: "Unreviewed drive workbook" });
  assert.throws(() => defineRead(calculatorSpec("days360", dateFunctions.days360!, { ...dayCountSignature[2], local: undefined }, place)));
});
