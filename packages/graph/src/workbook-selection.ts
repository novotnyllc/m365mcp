import { z } from "zod";
import type { ReadSpec } from "./contracts.ts";
import { GraphError, object } from "./mail.ts";

export const addressSegment = "range(address='{address}')";
const root = "/me/drive/items/{driveItem-id}/workbook/";
const sheet = "worksheets/{id|name}";
const table = "tables/{id|name}";
const range = sheet + "/" + addressSegment;
const selects = new Map<string, readonly [string, string]>([
  [sheet, ["worksheet.get", "worksheet-get"]],
  [sheet + "/tables", ["worksheet.tables.list", "worksheet-list-tables"]],
  [sheet + "/charts", ["worksheet.charts.list", "worksheet-list-charts"]],
  [sheet + "/pivotTables", ["worksheet.pivotTables.list", "workbookworksheet-list-pivottables"]],
  [sheet + "/protection", ["worksheet.protection.get", "worksheetprotection-get"]],
  [sheet + "/usedRange", ["worksheet.usedRange.get", "worksheet-usedrange"]],
  [range, ["worksheet.range.get", "range-get"]],
  [range + "/format", ["range.format.get", "rangeformat-get"]],
  [range + "/format/font", ["range.font.get", "rangefont-get"]],
  [range + "/format/fill", ["range.fill.get", "rangefill-get"]],
  [range + "/format/borders", ["range.borders.list", "rangeborder-list"]],
  [table, ["table.get", "table-get"]],
  [table + "/columns", ["table.columns.list", "table-list-columns"]],
  [table + "/rows", ["table.rows.list", "table-list-rows"]],
  [table + "/range", ["table.range.get", "table-range"]],
  [table + "/headerRowRange", ["table.headerRowRange.get", "table-headerrowrange"]],
  [table + "/dataBodyRange", ["table.dataBodyRange.get", "table-databodyrange"]],
  [table + "/totalRowRange", ["table.totalRowRange.get", "table-totalrowrange"]],
  [table + "/sort", ["table.sort.get", "tablesort-get"]],
]);

// A display name can be a selector only through a reference issued from the
// checked list. This deliberately excludes formula syntax and action segments.
export const workbookName = z.string().min(1).max(255).regex(/^[\p{L}\p{N}_][\p{L}\p{M}\p{N}_. -]*$/u)
  .refine(name => !/[ .]$/.test(name) && !/^(?:add|itemAt|getItemAt|getItem|delete|range|count|value)$/i.test(name) &&
    !/^(?:_xlnm|_xlfn|microsoft\.graph)\./i.test(name));

export function validateNameProducer(spec: ReadSpec) {
  const chart = spec.op === "excel.worksheet.charts.list";
  const path = chart ? sheet + "/charts" : "names";
  const doc = chart ? "worksheet-list-charts" : "workbook-list-names";
  const fields = chart ? chartFields : nameFields;
  if (spec.method !== "GET" || !spec.workbook || spec.version !== "v1.0" || spec.paging !== "page" ||
      !chart && spec.op !== "excel.names.list" || spec.path !== root + path || spec.documentation !== doc ||
      spec.operationId !== "v1.0:api/" + doc + ".md#GET " + spec.path.replace(/\{[^}]+\}/g, "{}") ||
      spec.skipSelect || spec.skipTop || spec.produces?.field !== "name" ||
      spec.produces.as !== (chart ? "chartRef" : "nameRef") || spec.produces.kind !== (chart ? "excel.chart" : "excel.name") ||
      JSON.stringify(spec.fields) !== JSON.stringify(fields)) throw new Error("Invalid workbook name producer");
}

function rectangle(address: string) {
  const [, first, top, last = first, bottom = top] =
    /^([A-Z]{1,3})([1-9]\d{0,6})(?::([A-Z]{1,3})([1-9]\d{0,6}))?$/.exec(address) ?? [];
  if (!first || !last) return;
  const column = (s: string) => [...s].reduce((n, c) => 26 * n + c.charCodeAt(0) - 64, 0);
  const columnIndex = column(first) - 1;
  const rowIndex = Number(top) - 1;
  const columnCount = column(last) - columnIndex;
  const rowCount = Number(bottom) - rowIndex;
  if (rowCount < 1 || columnCount < 1 || column(last) > 16_384 || Number(bottom) > 1_048_576) return;
  return { rowIndex, columnIndex, rowCount, columnCount, cellCount: rowCount * columnCount };
}

function bounded(area: NonNullable<ReturnType<typeof rectangle>>) {
  return area.cellCount <= 2500 && area.rowCount <= 100 && area.columnCount <= 100;
}
export const a1 = z.string().max(21).refine(address => {
  const area = rectangle(address);
  return area && bounded(area);
});

const matrix = [["cell"]];
const grid = {
  address: "string", rowCount: "number", columnCount: "number", cellCount: "number",
  rowIndex: "number", columnIndex: "number", values: matrix, text: [["string"]], formulas: matrix, numberFormat: matrix,
};

const nameFields = { name: "string", type: "string", scope: "string", visible: "boolean" };
const chartFields = { name: "string", height: "number", width: "number", left: "number", top: "number" };
const text = { nullable: "string" }, flag = { nullable: "boolean" }, number = { nullable: "number" };
const comment = { content: "string", contentType: "string" };
const commentFields = { id: "bracedGuid", ...comment };
const chartPath = sheet + "/charts/{name}";
const namedPath = "names/{name}";
const taskPath = "worksheets/{worksheet-id}/tasks";
const commentTask = "comments/{comment-id}/task";
const taskFields = { title: "string", createdDateTime: text, completedDateTime: text, percentComplete: number, priority: number };
const task = { id: "guid", ...taskFields };
const assetReads = new Map<string, readonly [string, string, object]>([
  [taskPath, ["worksheet.tasks.list", "workbookworksheet-list-tasks", task]],
  [taskPath + "/{task-id}", ["worksheet.task.get", "workbookdocumenttask-get", task]],
  [commentTask, ["comment.task.get", "workbookdocumenttask-get", taskFields]],
  ["comments", ["comments.list", "workbook-list-comments", commentFields]],
  ["comments/{id}", ["comment.get", "workbookcomment-get", commentFields]],
  ["comments/{id}/replies", ["comment.replies.list", "workbookcomment-list-replies", comment]],
  [namedPath, ["name.get", "nameditem-get", nameFields]],
  [namedPath + "/range", ["name.range.get", "nameditem-range", grid]],
  [namedPath + "/range/format", ["name.range.format.get", "rangeformat-get", {
    columnWidth: number, rowHeight: number, horizontalAlignment: text, verticalAlignment: text, wrapText: flag }]],
  [namedPath + "/range/format/font", ["name.range.font.get", "rangefont-get", {
    bold: flag, color: text, italic: flag, name: text, size: number, underline: text }]],
  [namedPath + "/range/format/fill", ["name.range.fill.get", "rangefill-get", { color: text }]],
  [namedPath + "/range/format/borders", ["name.range.borders.list", "rangeborder-list", {
    sideIndex: "string", color: text, style: text, weight: text }]],
  [chartPath, ["chart.get", "chart-get", chartFields]],
  [chartPath + "/title", ["chart.title.get", "charttitle-get", { text, overlay: "boolean", visible: "boolean" }]],
  [chartPath + "/legend", ["chart.legend.get", "chartlegend-get", { position: "string", overlay: "boolean", visible: "boolean" }]],
  [chartPath + "/dataLabels", ["chart.dataLabels.get", "chartdatalabels-get", {
    position: text, separator: text, showBubbleSize: flag, showCategoryName: flag, showLegendKey: flag,
    showPercentage: flag, showSeriesName: flag, showValue: flag }]],
  [chartPath + "/series", ["chart.series.list", "chart-list-series", { name: "string" }]],
]);
for (const axis of ["valueAxis", "seriesAxis", "categoryAxis"]) {
  const path = chartPath + "/axes/" + axis + "/";
  const op = "chart." + axis + ".";
  assetReads.set(path + "title", [op + "title.get", "chartaxistitle-get", { text, visible: "boolean" }]);
  for (const line of axis === "valueAxis" ? ["majorGridlines", "minorGridlines"] : axis === "seriesAxis" ? ["majorGridlines"] : []) {
    assetReads.set(path + line, [op + line + ".get", "chartgridlines-get", { visible: "boolean" }]);
  }
}

export function workbookAsset(spec: Extract<ReadSpec, { method: "GET" }>) {
  const tail = spec.path.slice(root.length);
  const pin = assetReads.get(tail);
  const chart = tail.startsWith(chartPath);
  const beta = pin?.[2] === task || tail === commentTask;
  const comments = !beta && tail.startsWith("comments");
  const list = tail === "comments";
  const named = tail.startsWith(namedPath);
  const selector = (slot: string, key: string, type: string, kind: string, from: string, sheetParent = false) => {
    const rule = spec.consumes?.[key];
    return spec.ids?.[slot] === key && spec.args?.[key] === type && rule?.kind === "excel." + kind && !rule.global &&
      rule.from.length === 1 && rule.from[0] === "excel." + from &&
      rule.parents?.join() === (sheetParent ? "driveId,driveItemId,worksheetId" : "driveId,driveItemId");
  };
  const issuer = list ? "excel.comment" : tail === taskPath ? "excel.task" : undefined;
  if (!spec.path.startsWith(root) || !pin || spec.version !== (beta ? "beta" : "v1.0") || spec.op !== "excel." + pin[0] ||
      spec.documentation !== pin[1] || spec.operationId !== spec.version + ":api/" + pin[1] + ".md#GET " + spec.path.replace(/\{[^}]+\}/g, "{}") ||
      spec.paging !== (pin[0].endsWith(".list") ? "page" : "single") || spec.expandParent || spec.pagingKey ||
      !!spec.skipTop !== (comments && spec.paging === "page") || !!spec.skipSelect !== (comments || pin[2] === grid) ||
      JSON.stringify(spec.fields) !== JSON.stringify(pin[2]) ||
      (issuer ? spec.produces?.kind !== issuer || spec.produces.field !== "id" : spec.produces) ||
      tail === commentTask && !selector("comment-id", "commentId", "bracedGuid", "comment", "comments.list") ||
      pin[2] === task && (!selector("worksheet-id", "worksheetId", "bracedGuid", "worksheet", "worksheets.list") ||
        tail !== taskPath && !selector("task-id", "taskId", "guid", "task", "worksheet.tasks.list", true)) ||
      comments && !list && !selector("id", "commentId", "bracedGuid", "comment", "comments.list") ||
      named && !selector("name", "nameRef", "workbookName", "name", "names.list") ||
      chart && !(selector("id|name", "worksheetId", "bracedGuid", "worksheet", "worksheets.list") &&
        selector("name", "chartRef", "workbookName", "chart", "worksheet.charts.list", true))) {
    throw new Error("Invalid workbook asset");
  }
  return pin[2] === grid ? "range" : undefined;
}

export function workbookSelection(spec: Extract<ReadSpec, { method: "GET" }>, bound: Set<string>) {
  const tail = spec.path.slice(root.length);
  const pin = selects.get(tail);
  const worksheet = tail.startsWith(sheet);
  const name = worksheet ? "worksheetId" : "tableId";
  const source = worksheet ? "excel.worksheet" : "excel.table";
  const rule = spec.consumes?.[name];
  const normalized = spec.path.replace("{driveItem-id}", "{}").replace("{id|name}", "{}").replace("{address}", "<address>");
  const addressed = tail.startsWith(range);
  const area = tail === range || tail.endsWith("Range") || tail === table + "/range";
  const rows = tail === table + "/rows";
  if (!spec.path.startsWith(root) || !pin || spec.op !== "excel." + pin[0] || spec.documentation !== pin[1] ||
      spec.operationId !== "v1.0:api/" + pin[1] + ".md#GET " + normalized ||
      spec.paging !== (pin[0].endsWith(".list") ? "page" : "single") || spec.skipTop || spec.produces && !spec.produces.as ||
      !!spec.skipSelect !== (area && !addressed) || spec.ids?.["id|name"] !== name ||
      !area && (spec.fields.formulas || spec.fields.formulasLocal || spec.fields.formulasR1C1 || !rows && spec.fields.values) ||
      spec.args?.[name] !== (worksheet ? "bracedGuid" : "id") || addressed !== (spec.args.address === "a1") ||
      rule?.kind !== source || rule.from.length !== 1 || rule.from[0] !== source + "s.list" ||
      rule.parents?.length !== 2 || rule.parents[0] !== "driveId" || rule.parents[1] !== "driveItemId") {
    throw new Error("Invalid workbook selection");
  }
  if (addressed) bound.add("address");
  const fields = area ? grid : rows ? { index: "number", values: matrix } : undefined;
  if (fields && (Object.keys(spec.fields).length !== Object.keys(fields).length ||
      Object.entries(fields).some(([key, value]) => JSON.stringify(value) !== JSON.stringify(spec.fields[key])))) {
    throw new Error("Invalid cell projection");
  }
  return area ? "range" : rows ? "row" : undefined;
}

export function checkCells(kind: "range" | "row", data: unknown, address: unknown) {
  if (!object(data) || !Array.isArray(data.values)) throw new GraphError("provider_error");
  if (kind === "row") {
    if (data.values.length !== 1 || !Array.isArray(data.values[0]) || !data.values[0].length ||
        !Number.isSafeInteger(data.index) || Number(data.index) < 0) throw new GraphError("provider_error");
    if (data.values[0].length > 100) throw new GraphError("too_large");
    return;
  }
  const actual = typeof data.address === "string" && data.address.length <= 256 &&
    rectangle(data.address.slice(data.address.lastIndexOf("!") + 1));
  if (!actual) throw new GraphError("provider_error");
  if (!bounded(actual)) throw new GraphError("too_large");
  const requested = typeof address === "string" ? rectangle(address) : actual;
  if (!requested || JSON.stringify(actual) !== JSON.stringify(requested) ||
      Object.entries(requested).some(([key, n]) => data[key] !== n)) {
    throw new GraphError("provider_error");
  }
  for (const key of ["values", "formulas", "numberFormat", "text"]) {
    const matrix = data[key];
    if (!Array.isArray(matrix) || matrix.length !== actual.rowCount ||
        !matrix.every(row => Array.isArray(row) && row.length === actual.columnCount)) throw new GraphError("provider_error");
  }
}
