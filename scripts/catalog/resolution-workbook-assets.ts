import assert from "node:assert/strict";
import type { Transport } from "./resolution.ts";

const root = "/me/drive/items/{driveItem-id}/workbook/";
const charts = "worksheets/{id|name}/charts";
const named = "names/{name}";
const chart = charts + "/{name}";
const tasks = "worksheets/{worksheet-id}/tasks";
const routes = new Map<string, [string, string]>([
  ["comments", ["comments.list", "workbook-list-comments"]],
  ["comments/{id}", ["comment.get", "workbookcomment-get"]],
  ["comments/{id}/replies", ["comment.replies.list", "workbookcomment-list-replies"]],
  [named, ["name.get", "nameditem-get"]],
  [named + "/range", ["name.range.get", "nameditem-range"]],
  [named + "/range/format", ["name.range.format.get", "rangeformat-get"]],
  [named + "/range/format/font", ["name.range.font.get", "rangefont-get"]],
  [named + "/range/format/fill", ["name.range.fill.get", "rangefill-get"]],
  [named + "/range/format/borders", ["name.range.borders.list", "rangeborder-list"]],
  [chart, ["chart.get", "chart-get"]],
  [chart + "/title", ["chart.title.get", "charttitle-get"]],
  [chart + "/legend", ["chart.legend.get", "chartlegend-get"]],
  [chart + "/dataLabels", ["chart.dataLabels.get", "chartdatalabels-get"]],
  [chart + "/series", ["chart.series.list", "chart-list-series"]],
  [tasks, ["worksheet.tasks.list", "workbookworksheet-list-tasks"]],
  [tasks + "/{task-id}", ["worksheet.task.get", "workbookdocumenttask-get"]],
  ["comments/{comment-id}/task", ["comment.task.get", "workbookdocumenttask-get"]],
]);
for (const axis of ["valueAxis", "seriesAxis", "categoryAxis"]) {
  const path = chart + "/axes/" + axis + "/";
  const op = "chart." + axis + ".";
  routes.set(path + "title", [op + "title.get", "chartaxistitle-get"]);
  if (axis !== "categoryAxis") routes.set(path + "majorGridlines", [op + "majorGridlines.get", "chartgridlines-get"]);
  if (axis === "valueAxis") routes.set(path + "minorGridlines", [op + "minorGridlines.get", "chartgridlines-get"]);
}

export function workbookTask(t: Transport) {
  const id = routes.get(t.path.slice(root.length))?.[0];
  return t.path.startsWith(root) && t.version === "beta" && t.method === "GET" && t.id === "excel." + id &&
    (id === "worksheet.tasks.list" || id === "worksheet.task.get" || id === "comment.task.get");
}

// The worksheet list can use an explicitly selected workbook lookup. Its
// downstream read consumers still require a separately listed file.
export function listingOnly(rules: Record<string, { from: string[]; kind: string }> | undefined) {
  const item = rules?.driveItemId;
  if (!item?.from.includes("files.drive.root.byName.get")) return rules;
  assert.deepEqual(item.from, ["files.drive.root.children.list", "files.drive.item.children.list", "files.drive.root.byName.get"]);
  return { ...rules, driveItemId: { ...item, from: item.from.slice(0, 2) } };
}

// A chart also depends on the worksheet that produced it. Build the expected
// parent chain in order. No display name can replace a sealed reference.
export function assetTemplate(t: Transport, tail: string, registry: ReadonlyMap<string, Transport>) {
  if (t.method === "POST") return;
  if (!(tail.startsWith("comments") || tail.startsWith("names/") || tail.startsWith(charts + "/") ||
      tail.startsWith("worksheets/{worksheet-id}/"))) return;
  const route = routes.get(tail);
  const beta = workbookTask(t);
  const normalized = t.path.replace(/\{[^}]+\}/g, "{}");
  assert(route && t.id === "excel." + route[0] && t.authority === t.id && t.documentation === route[1] &&
    t.operationId === t.version + ":api/" + route[1] + ".md#GET " + normalized &&
    t.method === "GET" && t.version === (route[0].includes("task") ? "beta" : "v1.0") &&
    t.paging === (route[0].endsWith(".list") ? "page" : "single") && t.scope === "Files.ReadWrite" &&
    t.target === "me" && t.effect === "read", "unsupported workbook asset");
  const binding = JSON.parse(t.preconditions);
  const args: Record<string, string> = { driveId: "driveId", driveItemId: "driveItemId" };
  const ids: Record<string, string> = { "driveItem-id": "driveItemId" };
  const consumes: Record<string, unknown> = {
    driveId: { kind: "files.drive", from: ["files.drives.list"] },
    driveItemId: { kind: "files.driveItem", from: ["files.drive.root.children.list", "files.drive.item.children.list"],
      parents: ["driveId"] },
  };
  function requireParent(segment: string, key: string, type: string, kind: string, from: string, path: string) {
    const parent = registry.get(from);
    assert(parent && parent.id === from && parent.authority === from && parent.path === root + path &&
      parent.method === "GET" && parent.version === (path === tasks ? "beta" : "v1.0") &&
      parent.scope === t.scope && parent.target === "me" && parent.paging === "page" && parent.effect === "read",
    "missing workbook asset producer");
    const proof = JSON.parse(parent.preconditions);
    assert.deepEqual(proof.produces, type === "workbookName" ? { field: "name", kind, as: key } : { field: "id", kind });
    assert.deepEqual(path === "worksheets" ? listingOnly(proof.consumes) : proof.consumes, consumes);
    assert.deepEqual(proof.args, args);
    assert.deepEqual(proof.ids, ids);
    consumes[key] = { kind, from: [from], parents: Object.keys(args) };
    ids[segment] = key;
    args[key] = type;
  }
  if (tail.startsWith("worksheets/")) {
    requireParent(beta ? "worksheet-id" : "id|name", "worksheetId", "bracedGuid", "excel.worksheet",
      "excel.worksheets.list", "worksheets");
    if (!beta) requireParent("name", "chartRef", "workbookName", "excel.chart", "excel.worksheet.charts.list", charts);
    if (tail.endsWith("/{task-id}")) requireParent("task-id", "taskId", "guid", "excel.task", "excel.worksheet.tasks.list", tasks);
  } else if (tail.startsWith(named)) {
    requireParent("name", "nameRef", "workbookName", "excel.name", "excel.names.list", "names");
  } else if (tail !== "comments") {
    requireParent(beta ? "comment-id" : "id", "commentId", "bracedGuid", "excel.comment", "excel.comments.list", "comments");
  }
  assert.deepEqual(binding.consumes, consumes);
  assert.deepEqual(binding.args, args);
  assert.deepEqual(binding.ids, ids);
  assert.deepEqual(binding.produces, tail === tasks ? { field: "id", kind: "excel.task" } :
    tail === "comments" ? { field: "id", kind: "excel.comment" } : undefined);
  if (beta) {
    assert(binding.skipSelect === undefined && binding.skipTop === undefined, "unexpected workbook task query");
    assert.deepEqual(JSON.parse(t.projection), {
      ...(tail.startsWith("worksheets/") && { id: "guid" }), title: "string",
      createdDateTime: { nullable: "string" }, completedDateTime: { nullable: "string" },
      percentComplete: { nullable: "number" }, priority: { nullable: "number" },
    });
  } else if (tail.startsWith("comments")) {
    assert(binding.skipSelect === true && binding.skipTop === (t.paging === "page" ? true : undefined));
    assert.deepEqual(JSON.parse(t.projection), { ...(!tail.endsWith("replies") && { id: "bracedGuid" }),
      content: "string", contentType: "string" });
  }
  return normalized;
}
