import assert from "node:assert/strict";
import test from "node:test";
import { listNames, listWorksheets, selections } from "../../packages/graph/src/reads/excel.ts";
import { documentationSource, type Source } from "./families.ts";
import type { Transport } from "./resolution.ts";
import { workbookEvidence, workbookTemplate } from "./resolution-workbook.ts";

const sheet = listWorksheets.transport;
const base = JSON.parse(listNames.transport.preconditions);
const root = "/me/drive/items/{driveItem-id}/workbook/";
const charts = selections.find(r => r.operation.op === "excel.worksheet.charts.list")!.transport;
function issuing(t: Transport, kind: string, as: string) {
  return { ...t, preconditions: JSON.stringify({ ...JSON.parse(t.preconditions), produces: { field: "name", kind, as } }) };
}
const parents = [sheet, issuing(charts, "excel.chart", "chartRef"), issuing(listNames.transport, "excel.name", "nameRef")];

function child(parent: Transport, op: string, doc: string, tail: string, key: string, slot: string, type: string) {
  const p = JSON.parse(parent.preconditions);
  const path = parent.path + tail;
  return { ...parent, id: op, authority: op, documentation: doc, path, paging: "single",
    operationId: "v1.0:api/" + doc + ".md#GET " + path.replace(/\{[^}]+\}/g, "{}"),
    preconditions: JSON.stringify({
      ids: { ...p.ids, [slot]: key }, args: { ...p.args, [key]: type },
      consumes: { ...p.consumes, [key]: { kind: p.produces.kind, from: [parent.id], parents: Object.keys(p.args) } },
    }) };
}

test("a displayed chart or range name cannot bypass its workbook list or worksheet ancestry", () => {
  for (const [parent, op, doc, key] of [
    [parents[1]!, "excel.chart.title.get", "charttitle-get", "chartRef"],
    [parents[2]!, "excel.name.get", "nameditem-get", "nameRef"],
  ] as const) {
    const registry = new Map(parents.map(t => [t.id, t]));
    const t = child(parent, op, doc, key === "nameRef" ? "/{name}" : "/{name}/title", key, "name", "workbookName");
    assert.equal(workbookTemplate(t, registry), t.path.replace(/\{[^}]+\}/g, "{}"));
    const p = JSON.parse(t.preconditions);
    for (const delta of [{ consumes: {} }, { args: { ...p.args, [key]: "string" } },
      { consumes: { ...p.consumes, [key]: { ...p.consumes[key], parents: [] } } }]) {
      assert.throws(() => workbookTemplate({ ...t, preconditions: JSON.stringify({ ...p, ...delta }) }, registry));
    }
    registry.delete(parent.id);
    assert.throws(() => workbookTemplate(t, registry), /producer/);
  }
});

test("comment replies are text only and cannot issue comment IDs", () => {
  const id = "excel.comments.list";
  const comments = { ...sheet, id, authority: id, path: root + "comments", documentation: "workbook-list-comments",
    operationId: "v1.0:api/workbook-list-comments.md#GET /me/drive/items/{}/workbook/comments",
    projection: JSON.stringify({ id: "bracedGuid", content: "string", contentType: "string" }),
    preconditions: JSON.stringify({ ...base, produces: { field: "id", kind: "excel.comment" }, skipSelect: true, skipTop: true }) };
  const registry = new Map([[id, comments]]);
  assert(workbookTemplate(comments, registry));
  const read = child(comments, "excel.comment.replies.list", "workbookcomment-list-replies", "/{id}/replies",
    "commentId", "id", "bracedGuid");
  const replies = { ...read, paging: "page", projection: JSON.stringify({ content: "string", contentType: "string" }),
    preconditions: JSON.stringify({ ...JSON.parse(read.preconditions), skipSelect: true, skipTop: true }) };
  assert(workbookTemplate(replies, registry));
  assert.throws(() => workbookTemplate({ ...replies, projection: comments.projection }, registry));
});

test("beta task lists require own-drive beta helpers and a non-saving session", () => {
  const id = "excel.worksheet.tasks.list";
  const operationId = "beta:api/workbookworksheet-list-tasks.md#GET /me/drive/items/{}/workbook/worksheets/{}/tasks";
  const rows = new Map<string, { source: Source; group: { status: string; effect: string } }>();
  const pages = new Map<string, string[]>();
  const helpers = JSON.parse(sheet.preconditions).workbookHelpers.map((h: Transport, index: number) => {
    const source = documentationSource("beta", h.documentation, [sheet.scope], {
      topic: index ? "Excel" : "Files", subgroup: "item", request: h.method + " " + h.path.replace("{driveItem-id}", "{}"),
    });
    rows.set(source.id, { source, group: { status: "review", effect: ["read", "create session", "close session"][index]! } });
    pages.set("beta:api/" + h.documentation + ".md", [sheet.scope]);
    return { ...h, version: "beta", consumer: operationId, authority: id, operationId: source.id };
  });
  const binding = { args: { ...base.args, worksheetId: "bracedGuid" }, ids: { ...base.ids, "worksheet-id": "worksheetId" },
    consumes: { ...base.consumes, worksheetId: { kind: "excel.worksheet", from: [sheet.id], parents: Object.keys(base.args) } },
    produces: { field: "id", kind: "excel.task" }, workbookHelpers: helpers };
  const fields = { title: "string", createdDateTime: { nullable: "string" }, completedDateTime: { nullable: "string" },
    percentComplete: { nullable: "number" }, priority: { nullable: "number" } };
  const t = { ...sheet, id, authority: id, operationId, projection: JSON.stringify({ id: "guid", ...fields }),
    version: "beta" as const, documentation: "workbookworksheet-list-tasks",
    path: root + "worksheets/{worksheet-id}/tasks", preconditions: JSON.stringify(binding) };
  const registry = new Map<string, Transport>([[sheet.id, sheet], [t.id, t]]);
  assert(workbookTemplate(t, registry));
  const named = { ...binding, consumes: { ...binding.consumes, ...JSON.parse(sheet.preconditions).consumes } };
  assert.throws(() => workbookTemplate({ ...t, preconditions: JSON.stringify(named) }, registry));
  const task = child(t, "excel.worksheet.task.get", "workbookdocumenttask-get", "/{task-id}", "taskId", "task-id", "guid");
  const get = { ...task, operationId: task.operationId.replace("v1.0:", "beta:") };
  assert(workbookTemplate(get, registry));
  assert.throws(() => workbookTemplate({ ...get, projection: JSON.stringify(fields) }, registry));
  const comments = { ...sheet, id: "excel.comments.list", authority: "excel.comments.list", path: root + "comments",
    preconditions: JSON.stringify({ ...base, produces: { kind: "excel.comment", field: "id" } }) };
  registry.set(comments.id, comments);
  const related = child(comments, "excel.comment.task.get", "workbookdocumenttask-get", "/{comment-id}/task",
    "commentId", "comment-id", "bracedGuid");
  const commentTask = { ...related, operationId: related.operationId.replace("v1.0:", "beta:"), version: "beta" as const,
    projection: JSON.stringify(fields) };
  assert(workbookTemplate(commentTask, registry));
  assert.throws(() => workbookTemplate({ ...commentTask, projection: get.projection }, registry));
  const verify = (entry: Transport) => workbookEvidence(entry, "Excel", key => rows.get(key), pages);
  assert.deepEqual(verify(t), [...rows.keys()]);
  for (const drift of [{ version: "v1.0" }, { body: { persistChanges: true } }]) {
    assert.throws(() => verify({ ...t, preconditions: JSON.stringify({ ...binding,
      workbookHelpers: [helpers[0], { ...helpers[1], ...drift }, helpers[2]] }) }));
  }
});
