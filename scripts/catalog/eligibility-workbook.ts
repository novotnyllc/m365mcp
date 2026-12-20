import type { ReadOnlyNavigation } from "./eligibility-readonly.ts";
import { verifyRoutes } from "./eligibility-routes.ts";

const root = "/drives/{drive-id}/items/{driveItem-id}/workbook";
const sheet = root + "/worksheets/{workbookWorksheet-id}";
const chart = sheet + "/charts/{workbookChart-id}";
const both = ["PATCH", "DELETE"];
const remove = ["DELETE"];
const rules = new Map<string, ReadOnlyNavigation>();
const workbook = new Map<string, string>();
const ranges = new Map<string, string>();

function register(base: string, parent: string, property: string, resource: string, methods: string[],
  verbs = both, collection = false) {
  for (const version of ["v1.0", "beta"]) {
    for (const method of verbs) {
      const suffix = collection && method !== "POST" ? "/{" + resource + "-id}" : "";
      const key = version + " operation " + method + " " + base + "/" + property + suffix;
      rules.set(key, { parent, property, resource, methods });
      const group = parent === "workbookRange" ? ranges : workbook;
      group.set(key, parent + "." + property);
    }
  }
  return base + "/" + property;
}

register(root, "workbook", "operations", "workbookOperation", ["workbookoperation-get"], ["POST", ...both], true);
register(sheet, "workbookWorksheet", "protection", "workbookWorksheetProtection",
  ["worksheetprotection-get", "worksheetprotection-protect", "worksheetprotection-unprotect"]);

// Preserve the documented commands on a range or table, including formatting
// updates, clearing and applying sorts, and individual border operations.
function range(base: string) {
  register(base, "workbookRange", "sort", "workbookRangeSort", ["rangesort-apply"]);
  register(base, "workbookRange", "format", "workbookRangeFormat", [
    "rangeformat-get", "rangeformat-update", "rangeformat-list-borders", "rangeformat-post-borders",
    "rangeformat-autofitcolumns", "rangeformat-autofitrows",
  ], remove);
}
for (const axis of ["cell(row={row},column={column})", "range()", "range(address='{address}')",
  "usedRange()", "usedRange(valuesOnly={valuesOnly})"]) range(sheet + "/" + axis);
for (const base of [root, sheet]) {
  range(base + "/names/{workbookNamedItem-id}/range()");
  const table = base + "/tables/{workbookTable-id}";
  const column = table + "/columns/{workbookTableColumn-id}";
  register(table, "workbookTable", "sort", "workbookTableSort",
    ["tablesort-get", "tablesort-apply", "tablesort-clear", "tablesort-reapply"]);
  register(column, "workbookTableColumn", "filter", "workbookFilter", ["filter-apply", "filter-clear"]);
  range(table + "/rows/{workbookTableRow-id}/range()");
  for (const fn of ["dataBodyRange()", "headerRowRange()", "range()", "totalRowRange()"]) {
    range(table + "/" + fn);
    range(column + "/" + fn);
  }
}

// A chart format object can have editable children even when its own Methods
// section explicitly says None. Pin each child's method set independently.
function component(base: string, owner: string, property: string, type: string) {
  const api = type.toLowerCase();
  return register(base, owner, property, "workbook" + type, [api + "-get", api + "-update"], remove);
}
function format(base: string, type: string, parts: string[], target = type + "Format") {
  const parent = "workbookChart" + target;
  const path = register(base, "workbookChart" + type, "format", parent, []);
  if (parts.includes("font")) component(path, parent, "font", "ChartFont");
  if (parts.includes("line")) register(path, parent, "line", "workbookChartLineFormat",
    ["chartlineformat-get", "chartlineformat-update", "chartlineformat-clear"], remove);
  if (parts.includes("fill")) register(path, parent, "fill", "workbookChartFill", ["chartfill-clear", "chartfill-setsolidcolor"]);
}
format(chart, "", ["font", "fill"], "AreaFormat");
for (const part of ["DataLabels", "Legend", "Title"]) {
  const property = part.charAt(0).toLowerCase() + part.slice(1);
  const child = component(chart, "workbookChart", property, "Chart" + part);
  format(child, part, ["font", "fill"], part === "DataLabels" ? "DataLabelFormat" : part + "Format");
}
const axes = register(chart, "workbookChart", "axes", "workbookChartAxes", []);
for (const name of ["categoryAxis", "seriesAxis", "valueAxis"]) {
  const axis = component(axes, "workbookChartAxes", name, "ChartAxis");
  format(axis, "Axis", ["font", "line"]);
  const title = component(axis, "workbookChartAxis", "title", "ChartAxisTitle");
  format(title, "AxisTitle", ["font"]);
  for (const kind of ["majorGridlines", "minorGridlines"]) {
    const grid = component(axis, "workbookChartAxis", kind, "ChartGridlines");
    format(grid, "Gridlines", ["line"]);
  }
}
register(chart, "workbookChart", "series", "workbookChartSeries", [
  "chartseries-list", "chartseries-get", "chartseries-update", "chartseries-post-points",
  "chartseries-list-points", "chartseriescollection-itemat",
], remove, true);
const series = chart + "/series/{workbookChartSeries-id}";
format(series, "Series", ["line", "fill"]);
register(series, "workbookChartSeries", "points", "workbookChartPoint",
  ["chartpoint-list", "chartpoint-get", "chartpointscollection-itemat"], both, true);
format(series + "/points/{workbookChartPoint-id}", "Point", ["fill"]);

verifyRoutes(workbook, "5175baeeb4512987691d936a858bc095c184dd1b19dac45c4b2540e1b1bf6d0b");
verifyRoutes(ranges, "4a33f29e7508b461792d0ddf206b5eb30d8e0809f6ee6827039e045ba686a17c");

export function workbookMutation(key: string) {
  return rules.get(key);
}
