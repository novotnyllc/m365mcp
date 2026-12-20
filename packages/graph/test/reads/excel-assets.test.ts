import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import type { ReadContract } from "../../src/contracts.ts";
import { exampleDriveId as drive } from "../../src/drive-example.ts";
import { assets, listChartRefs, listNameRefs, listNames, listWorksheets, selections, tasks } from "../../src/reads/excel.ts";
import { listDrives, rootChildren } from "../../src/reads/files.ts";
import { evidenceReads, extraReads } from "../../src/registry.ts";
import { MailReader, type GraphGrant } from "../../src/transport.ts";

const book = "01ABCDEF", origin = "https://graph.microsoft.com", oid = "11111111-2222-4333-8444-555555555555";
const sheetId = "{FC034FA8-F8CC-4D24-9C0A-02A81B7792A0}", commentRaw = "{97A21473-8339-4BF0-BCB6-F55E4909FFB8}";
const taskRaw = "97A21473-8339-4BF0-BCB6-F55E4909FFB8", session = "cluster=A.session=opaque";
const sheet = { id: sheetId, name: "Sheet1", position: 0, visibility: "Visible" };
const mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const file = { id: book, name: "Budget.xlsx", size: 10, file: { mimeType: mime },
  parentReference: { driveId: drive, id: "01ROOT" }, eTag: "\"{1},1\"" };
const meta = { ...file, cTag: "\"c:{1},1\"" };
const disclosure = " Microsoft only offers this with Files.ReadWrite, a permission that can also change your files." +
  " The workbook is opened in a temporary session that never saves. It is closed afterwards or left to expire.";

// Every expectation below comes from this table and never from the descriptors under test. A slot names the reference
// a route placeholder takes, where that reference is issued and a raw provider value for it.
const slot = {
  worksheetId: { type: "bracedGuid", kind: "excel.worksheet", from: "excel.worksheets.list", raw: sheetId },
  commentId: { type: "bracedGuid", kind: "excel.comment", from: "excel.comments.list", raw: commentRaw },
  nameRef: { type: "workbookName", kind: "excel.name", from: "excel.names.list", raw: "Sales_9" },
  chartRef: { type: "workbookName", kind: "excel.chart", from: "excel.worksheet.charts.list", raw: "Chart 1" },
  taskId: { type: "guid", kind: "excel.task", from: "excel.worksheet.tasks.list", raw: taskRaw },
} as const;
type Slot = keyof typeof slot;
type Route = {
  suffix: string; version: "v1.0" | "beta"; tail: string; slug: string; topic: string; slots: Record<string, Slot>;
  row: Record<string, unknown>; plain: boolean; produces?: { field: string; kind: string };
};
const v1 = (suffix: string, tail: string, slug: string, topic: string, slots: Record<string, Slot>,
  row: Record<string, unknown>, more: Partial<Route> = {}): Route =>
  ({ suffix, version: "v1.0", tail, slug, topic, slots, row, plain: false, ...more });
const beta = (suffix: string, tail: string, slug: string, slots: Record<string, Slot>, row: Record<string, unknown>,
  more: Partial<Route> = {}): Route => ({ ...v1(suffix, tail, slug, "excel.comments", slots, row, more), version: "beta" });

const comment = { id: commentRaw, content: "plain text", contentType: "plain" };
const named = { name: "Sales_9", type: "Range", scope: "Workbook", visible: true };
const cells = { address: "Sheet1!A1:B2", rowCount: 2, columnCount: 2, cellCount: 4, rowIndex: 0, columnIndex: 0,
  values: [[1, true], ["a", null]], text: [["1", "TRUE"], ["a", ""]], formulas: [["=A2+1", true], ["a", null]],
  numberFormat: [["General", "General"], ["0.00", "General"]] };
const chart = { name: "Chart 1", height: 10, width: 25, left: 20, top: 0 };
const labels = { position: null, separator: null, showBubbleSize: false, showCategoryName: false, showLegendKey: false,
  showPercentage: false, showSeriesName: false, showValue: true };
const taskData = { title: "Test", createdDateTime: null, completedDateTime: null, percentComplete: 50, priority: 2 };
const remark = { id: "commentId" } as const, item = { name: "nameRef" } as const;
const figure = { "id|name": "worksheetId", name: "chartRef" } as const, on = "worksheets/{id|name}/charts/{name}";
const routes: readonly Route[] = [
  v1("comments.list", "comments", "workbook-list-comments", "excel.comments", {}, comment,
    { plain: true, produces: { field: "id", kind: "excel.comment" } }),
  v1("comment.get", "comments/{id}", "workbookcomment-get", "excel.comments", remark, comment, { plain: true }),
  v1("comment.replies.list", "comments/{id}/replies", "workbookcomment-list-replies", "excel.comments", remark,
    { content: "reply", contentType: "plain" }, { plain: true }),
  v1("name.get", "names/{name}", "nameditem-get", "excel.workbook", item, named),
  v1("name.range.get", "names/{name}/range", "nameditem-range", "excel.ranges", item, cells, { plain: true }),
  v1("name.range.format.get", "names/{name}/range/format", "rangeformat-get", "excel.ranges", item,
    { columnWidth: 64, rowHeight: 20, horizontalAlignment: "General", verticalAlignment: "Bottom", wrapText: false }),
  v1("name.range.font.get", "names/{name}/range/format/font", "rangefont-get", "excel.ranges", item,
    { bold: false, color: "#000000", italic: false, name: "Calibri", size: 11, underline: "None" }),
  v1("name.range.fill.get", "names/{name}/range/format/fill", "rangefill-get", "excel.ranges", item, { color: "#FFFFFF" }),
  v1("name.range.borders.list", "names/{name}/range/format/borders", "rangeborder-list", "excel.ranges", item,
    { sideIndex: "EdgeTop", color: "#000000", style: "Continuous", weight: "Thin" }),
  v1("chart.get", on, "chart-get", "excel.charts", figure, chart),
  v1("chart.title.get", on + "/title", "charttitle-get", "excel.charts", figure, { text: "Sales", overlay: false, visible: true }),
  v1("chart.legend.get", on + "/legend", "chartlegend-get", "excel.charts", figure,
    { position: "Right", overlay: false, visible: true }),
  v1("chart.dataLabels.get", on + "/dataLabels", "chartdatalabels-get", "excel.charts", figure, labels),
  v1("chart.series.list", on + "/series", "chart-list-series", "excel.charts", figure, { name: "Series1" }),
  ...["valueAxis", "seriesAxis", "categoryAxis"].map(axis => v1("chart." + axis + ".title.get",
    on + "/axes/" + axis + "/title", "chartaxistitle-get", "excel.charts", figure, { text: null, visible: false })),
  ...[["valueAxis", "majorGridlines"], ["valueAxis", "minorGridlines"], ["seriesAxis", "majorGridlines"]].map(([axis, line]) =>
    v1("chart." + axis + "." + line + ".get", on + "/axes/" + axis + "/" + line, "chartgridlines-get", "excel.charts",
      figure, { visible: true })),
  beta("worksheet.tasks.list", "worksheets/{worksheet-id}/tasks", "workbookworksheet-list-tasks",
    { "worksheet-id": "worksheetId" }, { id: taskRaw, ...taskData }, { produces: { field: "id", kind: "excel.task" } }),
  beta("worksheet.task.get", "worksheets/{worksheet-id}/tasks/{task-id}", "workbookdocumenttask-get",
    { "worksheet-id": "worksheetId", "task-id": "taskId" }, { id: taskRaw, ...taskData }),
  beta("comment.task.get", "comments/{comment-id}/task", "workbookdocumenttask-get", { "comment-id": "commentId" }, taskData),
];
const held: readonly ReadContract[] = [...assets, ...tasks];
const pairs = routes.map((route, index) => ({ route, read: held[index]! }));
const listed = (route: Route) => route.suffix.endsWith(".list");
const base = (route: Route) => "/" + route.version + "/me/drive/items/" + book;
const readPath = (route: Route) => base(route) + "/workbook/" +
  route.tail.replace(/\{([^}]+)\}/g, (_, name: string) => encodeURIComponent(slot[route.slots[name]!].raw));
const wire = (route: Route) => [
  ["GET", base(route), null], ["POST", base(route) + "/workbook/createSession", null], ["GET", readPath(route), session],
  ["POST", base(route) + "/workbook/closeSession", session], ["GET", base(route), null]];
const sent = (calls: readonly Request[], from: number) => calls.slice(from).map(req =>
  [req.method, new URL(req.url).pathname, req.headers.get("Workbook-Session-Id")]);
const reply = (route: Route, row: Record<string, unknown> = route.row, more: Record<string, unknown> = {}) => () =>
  Response.json(listed(route) ? { value: [{ ...row, extra: "hidden" }], ...more } : { ...row, extra: "hidden" });

async function fixture(t: TestContext) {
  const db = new DatabaseSync(":memory:"); t.after(() => db.close());
  const saved = new Map<string, string>(); const calls: Request[] = [];
  const all: readonly ReadContract[] = [listDrives, rootChildren, listWorksheets, listNameRefs, listChartRefs, ...held];
  const reader = new MailReader(() => ({
    async get(_, key) { return saved.get(key); },
    async put(_, value, _expires, verify) {
      verify(); const key = String(saved.size + 1).padStart(43, "x"); saved.set(key, value); return key;
    },
  }), { exec(query, ...params) { return db.prepare(query).all(...params); } }, all);
  const grant: GraphGrant = {
    identity: { tid: "tenant", oid }, clientId: "app", lineage: "first", generation: 1,
    revision: 1, rev: "current", policyVersion: "v1", rights: all.map(contract => contract.right), recheck() {},
    async dispatch(_id, prepare) {
      const start = prepare("synthetic"); this.recheck(); const result = await start(); this.recheck(); return result;
    },
  };
  const responses: (() => Response)[] = [
    () => Response.json({ value: [{ id: drive, name: "OneDrive", driveType: "business", owner: { user: { id: oid } } }] }),
    () => Response.json({ value: [file] })];
  t.mock.method(globalThis, "fetch", async (req: Request) => {
    calls.push(req); return responses.shift()?.() ?? new Response(null, { status: 500 });
  });
  const driveId = (await reader.read(grant, listDrives.operation.op, {})).items[0]?.id;
  const driveItemId = (await reader.read(grant, rootChildren.operation.op, { driveId })).items[0]?.id;
  const around = (read: () => Response, after: Record<string, unknown> = meta) => responses.splice(0, responses.length,
    () => Response.json(meta), () => Response.json({ id: session, persistChanges: false }, { status: 201 }), read,
    () => new Response(null, { status: 204 }), () => Response.json(after));
  const issue = async (read: ReadContract, args: Record<string, unknown>, row: Record<string, unknown>, key = "id") => {
    around(() => Response.json({ value: [row] }));
    return (await reader.read(grant, read.operation.op, args)).items[0]?.[key];
  };
  const files = { driveId, driveItemId };
  const worksheetId = await issue(listWorksheets, files, sheet);
  const refs = {
    ...files, worksheetId, commentId: await issue(assets[0]!, files, comment),
    nameRef: await issue(listNameRefs, files, named, "nameRef"),
    chartRef: await issue(listChartRefs, { ...files, worksheetId }, chart, "chartRef"),
    taskId: await issue(tasks[0]!, { ...files, worksheetId }, { id: taskRaw, ...taskData }),
  };
  const args = (route: Route) => ({ ...files, ...Object.fromEntries(Object.values(route.slots).map(name => [name, refs[name]])) });
  return { reader, grant, calls, around, issue, refs, args };
}

test("held workbook asset and task reads match the pinned routes, bindings and projections", () => {
  assert.equal(held.length, routes.length);
  assert.equal(new Set(held.map(read => read.operation.op)).size, 23);
  for (const { route, read } of pairs) {
    const op = "excel." + route.suffix, path = "/me/drive/items/{driveItem-id}/workbook/" + route.tail;
    const operationId = route.version + ":api/" + route.slug + ".md#GET " + path.replace(/\{[^}]+\}/g, "{}");
    const added = Object.values(route.slots), keys = ["driveId", "driveItemId", ...added];
    const { preconditions, projection, ...transport } = read.transport;
    assert.deepEqual({ ...transport, id: undefined }, {
      id: undefined, version: route.version, method: "GET", path, operationId, documentation: route.slug,
      scope: "Files.ReadWrite", target: "me", effect: "read", authority: op, paging: listed(route) ? "page" : "single",
    }, op);
    assert.deepEqual(Object.keys(JSON.parse(projection)), Object.keys(route.row), op);
    const helper = (method: string, tail: string, documentation: string, body: unknown) => ({
      method, path: "/me/drive/items/{driveItem-id}" + tail, documentation, body, consumer: operationId, authority: op,
      scope: "Files.ReadWrite", version: route.version,
      operationId: route.version + ":api/" + documentation + ".md#" + method + " /me/drive/items/{}" + tail,
    });
    assert.deepEqual(JSON.parse(preconditions), {
      args: { driveId: "driveId", driveItemId: "driveItemId", ...Object.fromEntries(added.map(name => [name, slot[name].type])) },
      ids: { "driveItem-id": "driveItemId", ...route.slots },
      consumes: {
        driveId: { kind: "files.drive", from: ["files.drives.list"] },
        driveItemId: { kind: "files.driveItem", parents: ["driveId"],
          from: ["files.drive.root.children.list", "files.drive.item.children.list"] },
        ...Object.fromEntries(added.map((name, index) => [name,
          { kind: slot[name].kind, from: [slot[name].from], parents: keys.slice(0, index + 2) }])),
      },
      workbookHelpers: [helper("GET", "", "driveitem-get", null),
        helper("POST", "/workbook/createSession", "workbook-createsession", { persistChanges: false }),
        helper("POST", "/workbook/closeSession", "workbook-closesession", null)],
      ...(route.produces ? { produces: route.produces } : {}),
      ...(route.plain ? { skipSelect: true } : {}), ...(route.plain && listed(route) ? { skipTop: true } : {}),
    }, op);
    assert.equal(read.operation.op, op);
    assert.equal(read.operation.topic, route.topic, op);
    assert.equal(read.operation.effect, "read", op);
    const schema = read.operation.args as { required: string[]; additionalProperties: boolean };
    assert.deepEqual([schema.required, schema.additionalProperties], [keys, false], op);
    assert.deepEqual([read.right.id, read.right.revision, read.right.scopes], [op, "1", ["Files.ReadWrite"]], op);
    assert.deepEqual(read.right.requiresAny, [["files.drives.list"],
      ["files.drive.root.children.list", "files.drive.item.children.list"], ...added.map(name => [slot[name].from])], op);
    assert.ok(read.right.description.endsWith(disclosure), op);
    assert.equal(read.right.description.includes(" This uses a Microsoft preview endpoint that can change."),
      route.version === "beta", op);
    for (const label of Object.values(read.operation.label)) assert.ok(label.length > 0 && label.length <= 40, op + " " + label);
  }
});

test("held asset reads stay out of the registered reads and the reference lists carry their own revision", () => {
  const registered = [...evidenceReads, ...extraReads];
  for (const read of held) {
    assert.ok(!registered.includes(read), read.operation.op);
    assert.ok(!registered.some(entry => entry.operation.op === read.operation.op), read.operation.op);
  }
  const chartList = selections[2]!;
  assert.equal(chartList.operation.op, "excel.worksheet.charts.list");
  for (const [issuing, current, alias] of [[listNameRefs, listNames, "nameRef"], [listChartRefs, chartList, "chartRef"]] as const) {
    assert.ok(!registered.includes(issuing) && registered.includes(current), alias);
    assert.equal(issuing.operation.op, current.operation.op);
    assert.deepEqual([current.right.revision, issuing.right.revision], ["1", "2"], alias);
    assert.notEqual(issuing.right.limits, current.right.limits, alias);
    assert.equal(issuing.transport.projection, current.transport.projection, alias);
    assert.deepEqual(JSON.parse(issuing.transport.preconditions).produces,
      { field: "name", kind: alias === "nameRef" ? "excel.name" : "excel.chart", as: alias }, alias);
    assert.ok(!("produces" in JSON.parse(current.transport.preconditions)), alias);
    assert.match(issuing.operation.result, new RegExp(alias + ":string"));
    assert.doesNotMatch(current.operation.result, new RegExp(alias));
  }
});

test("each held asset read opens a non-persistent session, reads one exact route and keeps only its projection", async t => {
  const { reader, grant, calls, around, refs, args } = await fixture(t);
  for (const name of ["worksheetId", "commentId", "nameRef", "chartRef", "taskId"] as const) assert.match(String(refs[name]), /^ref_/);
  for (const { route, read } of pairs) {
    const before = calls.length; around(reply(route));
    const result = await reader.read(grant, read.operation.op, args(route));
    assert.deepEqual(sent(calls, before), wire(route), read.operation.op);
    const [, create, request] = calls.slice(before);
    assert.equal(new URL(request!.url).origin, origin);
    const keys = Object.keys(route.row).join(",");
    assert.equal(decodeURIComponent(new URL(request!.url).search.slice(1)),
      route.plain ? "" : "$select=" + keys + (listed(route) ? "&$top=5" : ""), read.operation.op);
    assert.equal(await create!.text(), "{\"persistChanges\":false}");
    for (const req of calls.slice(before)) {
      assert.equal(req.headers.get("Prefer"), null); assert.equal(req.redirect, "manual");
    }
    const [found, ...rest] = result.items;
    assert.deepEqual([result.complete, rest, "cursor" in result], [true, [], false], read.operation.op);
    if (route.produces) assert.match(String(found?.id), /^ref_/);
    const id = route.produces ? found?.id : route.suffix === "comment.get" ? refs.commentId : refs.taskId;
    assert.deepEqual(found, "id" in route.row ? { ...route.row, id } : route.row, read.operation.op);
  }
});

test("held asset reads refuse raw values, swapped references and references from another worksheet", async t => {
  const { reader, grant, calls, issue, refs, args } = await fixture(t);
  const { driveId, driveItemId, worksheetId, commentId, nameRef, chartRef, taskId } = refs;
  const other = await issue(listWorksheets, { driveId, driveItemId },
    { ...sheet, id: sheetId.replace("FC03", "FC04"), name: "Sheet2", position: 1 });
  assert.notEqual(other, worksheetId);
  const before = calls.length;
  const refused = (read: ReadContract, input: Record<string, unknown>, note: string) =>
    assert.rejects(reader.read(grant, read.operation.op, input), { code: "invalid_arguments" }, read.operation.op + " " + note);
  const op = (suffix: string) => pairs.find(({ route }) => route.suffix === suffix)!.read;
  for (const { route, read } of pairs) {
    const last = Object.values(route.slots).at(-1);
    await refused(read, last ? { ...args(route), [last]: slot[last].raw } : { driveId, driveItemId: book }, "raw");
    await refused(read, { ...args(route), sessionId: session }, "extra key");
    if (last) await refused(read, { ...args(route), [last]: undefined }, "missing");
    if (route.slots["id|name"]) await refused(read, { ...args(route), worksheetId: other }, "another worksheet");
  }
  await refused(op("chart.get"), { driveId, driveItemId, worksheetId, chartRef: nameRef }, "name as chart");
  await refused(op("name.get"), { driveId, driveItemId, nameRef: chartRef }, "chart as name");
  await refused(op("comment.get"), { driveId, driveItemId, commentId: worksheetId }, "worksheet as comment");
  await refused(op("comment.task.get"), { driveId, driveItemId, commentId: taskId }, "task as comment");
  await refused(op("worksheet.tasks.list"), { driveId, driveItemId, worksheetId: commentId }, "comment as worksheet");
  await refused(op("worksheet.task.get"), { driveId, driveItemId, worksheetId: other, taskId }, "task of another worksheet");
  await refused(op("worksheet.task.get"), { driveId, driveItemId, worksheetId, taskId: commentId }, "comment as task");
  assert.equal(calls.length, before);
});

test("held asset projections refuse other content types, other names and out-of-range task values", () => {
  const project = (suffix: string, row: Record<string, unknown>) => {
    const { route, read } = pairs.find(({ route }) => route.suffix === suffix)!;
    const raw = Object.fromEntries(Object.values(route.slots).map(name => [name, slot[name].raw]));
    return () => read.plan({ driveId: drive, driveItemId: book, ...raw }).project(row);
  };
  const error = { code: "provider_error" };
  assert.deepEqual(project("comment.get", { ...comment, mentions: [] })(), comment);
  assert.deepEqual(project("comment.replies.list", { id: "private", content: "reply", contentType: "plain" })(),
    { content: "reply", contentType: "plain" });
  for (const suffix of ["comments.list", "comment.get", "comment.replies.list"]) {
    assert.throws(project(suffix, { ...comment, contentType: "html" }), error, suffix);
    assert.throws(project(suffix, { ...comment, contentType: "mention" }), error, suffix);
  }
  assert.throws(project("comment.get", { ...comment, id: sheetId }), error);
  assert.deepEqual(project("name.get", { ...named, value: "Sheet1!$A$1" })(), named);
  assert.throws(project("name.get", { ...named, scope: "Worksheet" }), error);
  assert.throws(project("name.get", { ...named, name: "Sales_8" }), error);
  assert.deepEqual(project("chart.get", { ...chart, id: "private" })(), chart);
  assert.throws(project("chart.get", { ...chart, name: "Chart 2" }), error);
  assert.deepEqual(project("comment.task.get", { ...taskData, id: taskRaw, assignees: [] })(), taskData);
  for (const patch of [{ priority: 11 }, { priority: 0.5 }, { percentComplete: 101 }, { percentComplete: -1 }]) {
    for (const suffix of ["worksheet.tasks.list", "worksheet.task.get", "comment.task.get"]) {
      assert.throws(project(suffix, { id: taskRaw, ...taskData, ...patch }), error,
        suffix + " " + JSON.stringify(patch));
    }
  }
  assert.throws(project("name.range.get", { ...cells, rowCount: 3 }), error);
  assert.throws(project("name.range.get", { ...cells, values: [[1, { nested: true }], ["a", null]] }), error);
});

test("a held asset list never continues and a reference list refuses unsafe names", async t => {
  const { reader, grant, calls, around, args } = await fixture(t);
  const lists = pairs.filter(({ route }) => listed(route));
  assert.deepEqual(lists.map(({ route }) => route.suffix), ["comments.list", "comment.replies.list",
    "name.range.borders.list", "chart.series.list", "worksheet.tasks.list"]);
  for (const { route, read } of lists) {
    const before = calls.length; around(reply(route, route.row, { "@odata.nextLink": origin + readPath(route) + "?$skip=1" }));
    await assert.rejects(reader.read(grant, read.operation.op, args(route)), { code: "provider_error" }, read.operation.op);
    assert.deepEqual(sent(calls, before).slice(0, 4), wire(route).slice(0, 4), read.operation.op);
    assert.equal(sent(calls, before).filter(([, path]) => String(path).endsWith("/closeSession")).length, 1);
  }
  const { driveId, driveItemId, worksheetId } = args(routes[9]!) as Record<string, unknown>;
  for (const name of ["", ".", "..", "$count", "itemAt", "A/B", "A\\B", "A%2FB", "x()", "x'", "a\n", "a".repeat(256)]) {
    for (const [read, input, row] of [[listNameRefs, { driveId, driveItemId }, named],
      [listChartRefs, { driveId, driveItemId, worksheetId }, chart]] as const) {
      around(() => Response.json({ value: [{ ...row, name }] }));
      await assert.rejects(reader.read(grant, read.operation.op, input), { code: "provider_error" },
        read.operation.op + " " + JSON.stringify(name));
    }
  }
  for (const [read, input, row] of [[listNameRefs, { driveId, driveItemId }, named],
    [listChartRefs, { driveId, driveItemId, worksheetId }, chart]] as const) {
    around(() => Response.json({ value: [row], "@odata.nextLink": origin + "/v1.0/next" }));
    await assert.rejects(reader.read(grant, read.operation.op, input), { code: "provider_error" });
  }
});

test("held asset reads fail on a changed file, need their own right and never retry a throttled read", async t => {
  const { reader, grant, calls, around, args } = await fixture(t);
  const chosen = pairs.filter(({ route }) =>
    ["comment.get", "name.range.get", "chart.title.get", "worksheet.task.get"].includes(route.suffix));
  assert.equal(chosen.length, 4);
  for (const { route, read } of chosen) {
    for (const patch of [{ eTag: "\"{1},2\"" }, { cTag: "\"c:{1},2\"" }, { name: "Renamed.xlsx" }]) {
      const before = calls.length; around(reply(route), { ...meta, ...patch });
      await assert.rejects(reader.read(grant, read.operation.op, args(route)), { code: "provider_error" },
        read.operation.op + " " + JSON.stringify(patch));
      assert.deepEqual(sent(calls, before), wire(route));
    }
    const before = calls.length;
    const rights = grant.rights.filter(right => right !== read.right);
    await assert.rejects(reader.read({ ...grant, rights }, read.operation.op, args(route)), { code: "unavailable" });
    assert.equal(calls.length, before);
  }
  const { route, read } = chosen[2]!, before = calls.length;
  around(() => new Response(null, { status: 429, headers: { "Retry-After": "1" } }));
  await assert.rejects(reader.read(grant, read.operation.op, args(route)), { code: "throttled" });
  assert.deepEqual(sent(calls, before), wire(route).slice(0, 3));
  await assert.rejects(reader.read(grant, read.operation.op, args(route)), { code: "throttled" });
  assert.equal(calls.length, before + 3);
});
