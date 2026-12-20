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
      spec.paging !== (pin[0].endsWith(".list") ? "page" : "single") || spec.skipTop || spec.produces ||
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
