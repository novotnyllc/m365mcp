import { defineRead, type ReadSpec } from "../contracts.ts";
import { exampleDriveId } from "../drive-example.ts";
import type { Fields } from "../projection.ts";
import { booleanFunctions } from "../boolean-functions.ts";
import { dateFunctions } from "../date-functions.ts";
import { numericFunctions } from "../numeric-functions.ts";
import { textFunctions } from "../text-functions.ts";

const item = "/me/drive/items/{driveItem-id}/workbook/";
const source = "v1.0:api/";
const disclosure = " Microsoft only offers this with Files.ReadWrite, a permission that can also change your files." +
  " The workbook is opened in a temporary session that never saves. It is closed afterwards or left to expire.";

// Every workbook read names a business drive and an .xlsx item through Files references. The drive is ancestry only. The
// request addresses the item under the signed-in user's default drive, and the item, its location, type, version and
// content tag are checked before and after a session opened with persistChanges false. A throttled or failed read can
// skip the close call, and the unsaved session then expires on the service. Results are the live workbook state inside
// that session and carry no claim about a saved file version.
const shared = {
  topic: "excel.workbook", source: "Excel", revision: "1", scope: "Files.ReadWrite", target: "me", effect: "read",
  version: "v1.0", method: "GET", paging: "page", workbook: true,
  example: { driveId: exampleDriveId, driveItemId: "01ABCDEF" },
  args: { driveId: "driveId", driveItemId: "driveItemId" }, ids: { "driveItem-id": "driveItemId" },
  consumes: {
    driveId: { kind: "files.drive", from: ["files.drives.list"] },
    driveItemId: {
      kind: "files.driveItem", from: ["files.drive.root.children.list", "files.drive.item.children.list"], parents: ["driveId"],
    },
  },
} as const;

// Worksheet IDs are brace-wrapped GUIDs. Cell content is never selected. This is the only workbook read that also
// accepts an item reference from the exact root filename lookup. Every other read keeps the listing-only sources.
export const listWorksheets = defineRead({
  ...shared, op: "excel.worksheets.list", revision: "2",
  consumes: { ...shared.consumes,
    driveItemId: { ...shared.consumes.driveItemId, from: [...shared.consumes.driveItemId.from, "files.drive.root.byName.get"] } },
  label: { en: "List worksheets", es: "Ver hojas de cálculo", ja: "ワークシートを表示" },
  description: "List the worksheets of an Excel workbook in your work or school OneDrive." + disclosure,
  terms: "excel workbook worksheets sheets tabs hojas libro ワークシート シート ブック",
  path: item + "worksheets", documentation: "workbook-list-worksheets",
  operationId: source + "workbook-list-worksheets.md#GET /me/drive/items/{}/workbook/worksheets",
  produces: { field: "id", kind: "excel.worksheet" },
  fields: { id: "bracedGuid", name: "string", position: "number", visibility: "string" },
});

// Table IDs are opaque strings such as "99". Rows, columns and ranges are never selected.
export const listTables = defineRead({
  ...shared, op: "excel.tables.list",
  label: { en: "List tables", es: "Ver tablas", ja: "テーブルを表示" },
  description: "List the tables of an Excel workbook in your work or school OneDrive." + disclosure,
  terms: "excel workbook tables tablas libro テーブル ブック",
  path: item + "tables", documentation: "table-list",
  operationId: source + "table-list.md#GET /me/drive/items/{}/workbook/tables",
  produces: { field: "id", kind: "excel.table" },
  fields: { id: "id", name: "string", showHeaders: "boolean", showTotals: "boolean", style: "string" },
});

// A named item has no ID. Its value and comment can hold formulas or cell content and are never selected.
const names = {
  ...shared, op: "excel.names.list",
  label: { en: "List named items", es: "Ver nombres definidos", ja: "名前付きアイテムを表示" },
  description: "List the named items of an Excel workbook in your work or school OneDrive." + disclosure,
  terms: "excel workbook names named items ranges nombres definidos libro 名前 名前付き範囲 ブック",
  path: item + "names", documentation: "workbook-list-names",
  operationId: source + "workbook-list-names.md#GET /me/drive/items/{}/workbook/names",
  fields: { name: "string", type: "string", scope: "string", visible: "boolean" },
} as const;
export const listNames = defineRead(names);
// The same list with a reference for each exact name, as the named item reads require. Exported for review. It
// replaces the registered list only together with a new revision of its right.
export const listNameRefs = defineRead({
  ...names, revision: "2", produces: { field: "name", kind: "excel.name", as: "nameRef" },
});

// The comments page documents no session header and no OData query, so the request sends neither $select nor $top and
// the session rests on the workbook-wide session guidance. Only the comment ID, its text and its content type are kept.
// Rich content, mentions and replies are dropped. Exported for review and not yet part of the registered reads.
export const listComments = defineRead({
  ...shared, topic: "excel.comments", op: "excel.comments.list",
  label: { en: "List comments", es: "Ver comentarios", ja: "コメントを表示" },
  description: "List the comments of an Excel workbook in your work or school OneDrive. The result holds the text of" +
    " each comment." + disclosure,
  terms: "excel workbook comments notes review comentarios notas libro コメント メモ ブック",
  path: item + "comments", documentation: "workbook-list-comments",
  operationId: source + "workbook-list-comments.md#GET /me/drive/items/{}/workbook/comments",
  produces: { field: "id", kind: "excel.comment" }, skipSelect: true, skipTop: true,
  fields: { id: "bracedGuid", content: "string", contentType: "string" },
});

// A worksheet or table is named only by a reference from the workbook's own worksheet or table list. That reference is
// bound to the file version it was listed from, so a typed name, a raw ID or a reference from an earlier version is
// refused before any session opens. None of these reads issues a further reference.
const sheet = {
  base: "worksheets/{id|name}", ids: { ...shared.ids, "id|name": "worksheetId" },
  args: { ...shared.args, worksheetId: "bracedGuid" },
  example: { ...shared.example, worksheetId: "{00000000-0001-0000-0000-000000000000}" },
  consumes: { ...shared.consumes,
    worksheetId: { kind: "excel.worksheet", from: ["excel.worksheets.list"], parents: ["driveId", "driveItemId"] } },
} as const;
const table = {
  base: "tables/{id|name}", ids: { ...shared.ids, "id|name": "tableId" }, args: { ...shared.args, tableId: "id" },
  example: { ...shared.example, tableId: "99" },
  consumes: { ...shared.consumes,
    tableId: { kind: "excel.table", from: ["excel.tables.list"], parents: ["driveId", "driveItemId"] } },
} as const;
// The address is a plain uppercase A1 cell or rectangle without a sheet name. It only selects cells and is never
// evaluated as a formula.
const cells = {
  ...sheet, base: sheet.base + "/range(address='{address}')", args: { ...sheet.args, address: "a1" },
  example: { ...sheet.example, address: "A1:B2" },
} as const;

const place = " of an Excel workbook in your work or school OneDrive.";
const named = " The range is a plain A1 address such as A1:B2 that only selects cells and is never evaluated as a formula.";
const content = " The result holds cell values, displayed text, number formats and formulas as stored text for at most" +
  " 100 rows, 100 columns and 2,500 cells. A larger range, or one whose content does not fit in a single result," +
  " returns nothing.";
const grid = {
  address: "string", rowCount: "number", columnCount: "number", cellCount: "number", rowIndex: "number",
  columnIndex: "number", values: [["cell"]], text: [["string"]], formulas: [["cell"]], numberFormat: [["cell"]],
} as const;
const tableFields = { id: "id", name: "string", showHeaders: "boolean", showTotals: "boolean", style: "string" } as const;
const text = { nullable: "string" } as const, flag = { nullable: "boolean" } as const;
const number = { nullable: "number" } as const;
const format = {
  columnWidth: number, rowHeight: number, horizontalAlignment: text, verticalAlignment: text, wrapText: flag,
} as const;
const font = { bold: flag, color: text, italic: flag, name: text, size: number, underline: text } as const;
const fill = { color: text } as const;
const border = { sideIndex: "string", color: text, style: text, weight: text } as const;

type Label = { en: string; es: string; ja: string };
type Parent = Pick<Parameters<typeof defineRead>[0], "ids" | "args" | "example" | "consumes"> & { base: string };
type Issued = { field: "name"; kind: "excel.chart"; as: "chartRef" };
function select(parent: Parent, tail: string, suffix: string, documentation: string,
  topic: string, label: Label, description: string, terms: string, fields: Fields, skipSelect?: true, skipTop?: true,
  produces?: Issued) {
  const path = item + parent.base + tail;
  return defineRead({
    ...shared, topic, op: "excel." + suffix, label, description: description + disclosure,
    terms: "excel workbook libro ブック " + terms, path, documentation, paging: suffix.endsWith(".list") ? "page" : "single",
    operationId: source + documentation + ".md#GET " + path.replace("{address}", "<address>").replace(/\{[^}]+\}/g, "{}"),
    ids: parent.ids, args: parent.args, example: parent.example, consumes: parent.consumes, fields, skipSelect, skipTop,
    ...(produces ? { revision: "2", produces } : {}),
  });
}
const charts = (produces?: Issued) => select(sheet, "/charts", "worksheet.charts.list", "worksheet-list-charts",
  "excel.workbook", { en: "List charts on a worksheet", es: "Ver gráficos de una hoja", ja: "ワークシートのグラフを表示" },
  "List the name, size and position of the charts on one worksheet" + place,
  "worksheet charts graphs hoja gráficos ワークシート グラフ",
  { name: "string", height: "number", width: "number", left: "number", top: "number" }, undefined, undefined, produces);
// The chart list with a reference for each exact chart name, as the chart reads require. Exported for review. It
// replaces the registered list only together with a new revision of its right.
export const listChartRefs = charts({ field: "name", kind: "excel.chart", as: "chartRef" });

// Sheet, table and range reads in three consent groups. Structure reads keep to names, positions and settings. Chart,
// PivotTable and column IDs, the IDs of tables listed under a worksheet, table column values, protection options and
// sort conditions are never selected. A list returns one page and fails when the service reports more. A range without
// an address is bounded by the service's reply alone, so a larger used range or table returns nothing.
export const selections = Object.freeze([
  select(sheet, "", "worksheet.get", "worksheet-get", "excel.workbook",
    { en: "Get a worksheet", es: "Ver una hoja de cálculo", ja: "ワークシートを取得" },
    "Get the name, position and visibility of one worksheet" + place, "worksheet sheet tab hoja ワークシート シート",
    { id: "bracedGuid", name: "string", position: "number", visibility: "string" }),
  select(sheet, "/tables", "worksheet.tables.list", "worksheet-list-tables", "excel.workbook",
    { en: "List tables on a worksheet", es: "Ver tablas de una hoja", ja: "ワークシートのテーブルを表示" },
    "List the name, style and header and total row settings of the tables on one worksheet" + place,
    "worksheet tables hoja tablas ワークシート テーブル",
    { name: "string", showHeaders: "boolean", showTotals: "boolean", style: "string" }),
  charts(),
  select(sheet, "/pivotTables", "worksheet.pivotTables.list", "workbookworksheet-list-pivottables", "excel.workbook",
    { en: "List PivotTables on a worksheet", es: "Ver tablas dinámicas de una hoja", ja: "ワークシートのピボットテーブルを表示" },
    "List the names of the PivotTables on one worksheet" + place,
    "worksheet pivottables pivot hoja tablas dinámicas ワークシート ピボットテーブル", { name: "string" }),
  select(sheet, "/protection", "worksheet.protection.get", "worksheetprotection-get", "excel.workbook",
    { en: "Check worksheet protection", es: "Ver protección de una hoja", ja: "ワークシートの保護を確認" },
    "Check whether one worksheet" + place.slice(0, -1) + " is protected.",
    "worksheet protection protected locked hoja protección protegida ワークシート 保護", { protected: "boolean" }),
  select(sheet, "/usedRange", "worksheet.usedRange.get", "worksheet-usedrange", "excel.ranges",
    { en: "Read the used cells of a worksheet", es: "Leer celdas usadas de una hoja", ja: "ワークシートの使用範囲を読む" },
    "Read the used cells of one worksheet" + place + content,
    "worksheet used range cells values formulas hoja celdas valores fórmulas 使用範囲 セル 値 数式", grid, true),
  select(cells, "", "worksheet.range.get", "range-get", "excel.ranges",
    { en: "Read a cell range", es: "Leer un rango de celdas", ja: "セル範囲を読む" },
    "Read a cell range you name on one worksheet" + place + named + content,
    "range cells values formulas text rango celdas valores fórmulas セル 範囲 値 数式", grid),
  select(cells, "/format", "range.format.get", "rangeformat-get", "excel.ranges",
    { en: "Read cell range formatting", es: "Ver formato de un rango", ja: "セル範囲の書式を表示" },
    "Read the column width, row height, alignment and text wrapping of a cell range you name on one worksheet" + place +
      named + " A setting that differs across the range comes back empty.",
    "range format width height alignment wrap rango formato alineación 範囲 書式 配置", format),
  select(cells, "/format/font", "range.font.get", "rangefont-get", "excel.ranges",
    { en: "Read cell range font", es: "Ver fuente de un rango", ja: "セル範囲のフォントを表示" },
    "Read the font name, size, color and style of a cell range you name on one worksheet" + place + named +
      " A setting that differs across the range comes back empty.",
    "range font bold italic color size rango fuente negrita 範囲 フォント 太字", font),
  select(cells, "/format/fill", "range.fill.get", "rangefill-get", "excel.ranges",
    { en: "Read cell range fill color", es: "Ver relleno de un rango", ja: "セル範囲の塗りつぶしを表示" },
    "Read the fill color of a cell range you name on one worksheet" + place + named +
      " A color that differs across the range comes back empty.",
    "range fill background color rango relleno color fondo 範囲 塗りつぶし 背景色", fill),
  select(cells, "/format/borders", "range.borders.list", "rangeborder-list", "excel.ranges",
    { en: "List cell range borders", es: "Ver bordes de un rango", ja: "セル範囲の罫線を表示" },
    "List the side, color, line style and weight of the borders of a cell range you name on one worksheet" + place + named,
    "range borders lines rango bordes líneas 範囲 罫線", border),
  select(table, "", "table.get", "table-get", "excel.workbook",
    { en: "Get a table", es: "Ver una tabla", ja: "テーブルを取得" },
    "Get the name, style and header and total row settings of one table" + place, "table tabla テーブル", tableFields),
  select(table, "/columns", "table.columns.list", "table-list-columns", "excel.workbook",
    { en: "List table columns", es: "Ver columnas de una tabla", ja: "テーブルの列を表示" },
    "List the column names of one table" + place, "table columns headers tabla columnas テーブル 列",
    { index: "number", name: "string" }),
  select(table, "/rows", "table.rows.list", "table-list-rows", "excel.tables",
    { en: "Read table rows", es: "Leer filas de una tabla", ja: "テーブルの行を読む" },
    "Read the cell values of the first rows of one table" + place +
      " It returns at most 10 rows of up to 100 columns and cannot continue past them. Rows whose content does not fit" +
      " in a single result return nothing.",
    "table rows values data tabla filas valores datos テーブル 行 値", { index: "number", values: [["cell"]] }),
  select(table, "/range", "table.range.get", "table-range", "excel.tables",
    { en: "Read a whole table", es: "Leer una tabla completa", ja: "テーブル全体を読む" },
    "Read every cell of one table" + place + content,
    "table range cells values formulas tabla celdas valores fórmulas テーブル セル 値 数式", grid, true),
  select(table, "/headerRowRange", "table.headerRowRange.get", "table-headerrowrange", "excel.tables",
    { en: "Read table headers", es: "Leer encabezados de una tabla", ja: "テーブルの見出し行を読む" },
    "Read the header row of one table" + place + content,
    "table header row headings tabla encabezados テーブル 見出し ヘッダー", grid, true),
  select(table, "/dataBodyRange", "table.dataBodyRange.get", "table-databodyrange", "excel.tables",
    { en: "Read table data", es: "Leer datos de una tabla", ja: "テーブルのデータを読む" },
    "Read the data rows of one table" + place + content,
    "table data body rows values formulas tabla datos filas テーブル データ 行", grid, true),
  select(table, "/totalRowRange", "table.totalRowRange.get", "table-totalrowrange", "excel.tables",
    { en: "Read table totals", es: "Leer totales de una tabla", ja: "テーブルの集計行を読む" },
    "Read the total row of one table" + place + content,
    "table total row totals sum tabla totales テーブル 集計 合計", grid, true),
  select(table, "/sort", "table.sort.get", "tablesort-get", "excel.workbook",
    { en: "Check table sorting", es: "Ver orden de una tabla", ja: "テーブルの並べ替えを確認" },
    "Check the case matching and ordering method last used to sort one table" + place,
    "table sort order tabla orden ordenar テーブル 並べ替え", { matchCase: "boolean", method: "string" }),
]);

// A comment is named by a reference from the workbook's comment list. A named item or a chart is named by a reference
// that stands for its exact name in the listing it came from, so a typed name is refused before any session opens.
const remark = {
  base: "comments/{id}", ids: { ...shared.ids, id: "commentId" }, args: { ...shared.args, commentId: "bracedGuid" },
  example: { ...shared.example, commentId: "{00000000-0002-0000-0000-000000000000}" },
  consumes: { ...shared.consumes,
    commentId: { kind: "excel.comment", from: ["excel.comments.list"], parents: ["driveId", "driveItemId"] } },
} as const;
const namedItem = {
  base: "names/{name}", ids: { ...shared.ids, name: "nameRef" }, args: { ...shared.args, nameRef: "workbookName" },
  example: { ...shared.example, nameRef: "Sales_9" },
  consumes: { ...shared.consumes,
    nameRef: { kind: "excel.name", from: ["excel.names.list"], parents: ["driveId", "driveItemId"] } },
} as const;
const chartItem = {
  base: sheet.base + "/charts/{name}", ids: { ...sheet.ids, name: "chartRef" },
  args: { ...sheet.args, chartRef: "workbookName" }, example: { ...sheet.example, chartRef: "Chart 1" },
  consumes: { ...sheet.consumes, chartRef: {
    kind: "excel.chart", from: ["excel.worksheet.charts.list"], parents: ["driveId", "driveItemId", "worksheetId"] } },
} as const;
const whole = " The item must be a workbook-wide name.";
const axes = [
  ["valueAxis", "value axis", "eje de valores", "数値軸"], ["seriesAxis", "series axis", "eje de series", "系列軸"],
  ["categoryAxis", "category axis", "eje de categorías", "項目軸"],
] as const;
const lines = [
  ["valueAxis", "majorGridlines", "major", "principales", "目盛線"],
  ["valueAxis", "minorGridlines", "minor", "secundarias", "補助目盛線"],
  ["seriesAxis", "majorGridlines", "major", "principales", "目盛線"],
] as const;

// Comment, named item and chart reads. A comment read keeps plain text only and fails on any other content type. The
// comment pages document no session header and no OData query, so those requests send neither $select nor $top. A named
// item read never selects the item's value or comment, and its range is read under the same cell limits as any other
// range. Chart reads keep to names, layout and visibility settings. Series values, points, fonts and line formats are
// never selected. Exported for review and not yet part of the registered reads.
export const assets = Object.freeze([
  listComments,
  select(remark, "", "comment.get", "workbookcomment-get", "excel.comments",
    { en: "Get a comment", es: "Ver un comentario", ja: "コメントを取得" },
    "Get the text of one comment" + place, "comment note review comentario nota コメント メモ",
    { id: "bracedGuid", content: "string", contentType: "string" }, true),
  select(remark, "/replies", "comment.replies.list", "workbookcomment-list-replies", "excel.comments",
    { en: "List comment replies", es: "Ver respuestas de un comentario", ja: "コメントの返信を表示" },
    "List the text of the replies to one comment" + place,
    "comment replies thread comentario respuestas コメント 返信", { content: "string", contentType: "string" }, true, true),
  select(namedItem, "", "name.get", "nameditem-get", "excel.workbook",
    { en: "Get a named item", es: "Ver un nombre definido", ja: "名前付きアイテムを取得" },
    "Get the name, type, scope and visibility of one named item" + place + whole,
    "named item name nombre definido 名前 名前付き", { name: "string", type: "string", scope: "string", visible: "boolean" }),
  select(namedItem, "/range", "name.range.get", "nameditem-range", "excel.ranges",
    { en: "Read a named range", es: "Leer un rango con nombre", ja: "名前付き範囲を読む" },
    "Read the cells of one named range" + place + whole + content,
    "named range cells values formulas rango con nombre celdas valores fórmulas 名前付き範囲 セル 値 数式", grid, true),
  select(namedItem, "/range/format", "name.range.format.get", "rangeformat-get", "excel.ranges",
    { en: "Read named range formatting", es: "Ver formato de un rango con nombre", ja: "名前付き範囲の書式を表示" },
    "Read the column width, row height, alignment and text wrapping of one named range" + place + whole +
      " A setting that differs across the range comes back empty.",
    "named range format width height alignment wrap rango con nombre formato alineación 名前付き範囲 書式 配置", format),
  select(namedItem, "/range/format/font", "name.range.font.get", "rangefont-get", "excel.ranges",
    { en: "Read named range font", es: "Ver fuente de un rango con nombre", ja: "名前付き範囲のフォントを表示" },
    "Read the font name, size, color and style of one named range" + place + whole +
      " A setting that differs across the range comes back empty.",
    "named range font bold italic color size rango con nombre fuente negrita 名前付き範囲 フォント 太字", font),
  select(namedItem, "/range/format/fill", "name.range.fill.get", "rangefill-get", "excel.ranges",
    { en: "Read named range fill color", es: "Ver relleno de un rango con nombre", ja: "名前付き範囲の塗りつぶしを表示" },
    "Read the fill color of one named range" + place + whole + " A color that differs across the range comes back empty.",
    "named range fill background color rango con nombre relleno color fondo 名前付き範囲 塗りつぶし 背景色", fill),
  select(namedItem, "/range/format/borders", "name.range.borders.list", "rangeborder-list", "excel.ranges",
    { en: "List named range borders", es: "Ver bordes de un rango con nombre", ja: "名前付き範囲の罫線を表示" },
    "List the side, color, line style and weight of the borders of one named range" + place + whole,
    "named range borders lines rango con nombre bordes líneas 名前付き範囲 罫線", border),
  select(chartItem, "", "chart.get", "chart-get", "excel.charts",
    { en: "Get a chart", es: "Ver un gráfico", ja: "グラフを取得" },
    "Get the name, size and position of one chart on a worksheet" + place, "chart graph gráfico グラフ",
    { name: "string", height: "number", width: "number", left: "number", top: "number" }),
  select(chartItem, "/title", "chart.title.get", "charttitle-get", "excel.charts",
    { en: "Read a chart title", es: "Ver título de un gráfico", ja: "グラフのタイトルを表示" },
    "Read the title text of one chart on a worksheet" + place.slice(0, -1) + " and whether the title is shown and overlaid.",
    "chart title graph gráfico título グラフ タイトル", { text, overlay: "boolean", visible: "boolean" }),
  select(chartItem, "/legend", "chart.legend.get", "chartlegend-get", "excel.charts",
    { en: "Check a chart legend", es: "Ver leyenda de un gráfico", ja: "グラフの凡例を確認" },
    "Check the position of the legend of one chart on a worksheet" + place.slice(0, -1) +
      " and whether the legend is shown and overlaid.",
    "chart legend graph gráfico leyenda グラフ 凡例", { position: "string", overlay: "boolean", visible: "boolean" }),
  select(chartItem, "/dataLabels", "chart.dataLabels.get", "chartdatalabels-get", "excel.charts",
    { en: "Check chart data labels", es: "Ver etiquetas de datos de un gráfico", ja: "グラフのデータ ラベルを確認" },
    "Check the position, separator and display settings of the data labels of one chart on a worksheet" + place +
      " A setting that differs across the labels comes back empty.",
    "chart data labels graph gráfico etiquetas de datos グラフ データ ラベル", {
      position: text, separator: text, showBubbleSize: flag, showCategoryName: flag, showLegendKey: flag,
      showPercentage: flag, showSeriesName: flag, showValue: flag }),
  select(chartItem, "/series", "chart.series.list", "chart-list-series", "excel.charts",
    { en: "List chart series", es: "Ver series de un gráfico", ja: "グラフの系列を表示" },
    "List the names of the data series of one chart on a worksheet" + place,
    "chart series graph data gráfico series グラフ 系列", { name: "string" }),
  ...axes.map(([axis, en, es, ja]) => select(chartItem, "/axes/" + axis + "/title", "chart." + axis + ".title.get",
    "chartaxistitle-get", "excel.charts",
    { en: "Read a chart " + en + " title", es: "Ver título del " + es, ja: "グラフの" + ja + "のタイトルを表示" },
    "Read the title text of the " + en + " of one chart on a worksheet" + place.slice(0, -1) +
      " and whether the title is shown.",
    "chart axis title " + en + " gráfico título " + es + " グラフ 軸 タイトル " + ja, { text, visible: "boolean" })),
  ...lines.map(([axis, line, en, es, ja]) => {
    const [, across, eje, jiku] = axes.find(entry => entry[0] === axis)!;
    return select(chartItem, "/axes/" + axis + "/" + line, "chart." + axis + "." + line + ".get",
      "chartgridlines-get", "excel.charts", {
        en: "Check chart " + across + " " + en + " gridlines", es: "Ver líneas " + es + ", " + eje,
        ja: "グラフの" + jiku + "の" + ja + "を確認" },
      "Check whether the " + en + " gridlines of the " + across + " of one chart on a worksheet" + place.slice(0, -1) +
        " are shown.",
      "chart gridlines " + en + " " + across + " gráfico líneas de cuadrícula " + eje + " グラフ " + ja + " " + jiku,
      { visible: "boolean" });
  }),
]);

// Task reads exist only on the beta endpoint, so each one names beta in its version, source page and session helpers.
// A task belongs to a comment. Only its title, dates, progress and priority are kept, and assignees, changes and the
// linked comment are never selected. A worksheet task is named by a reference from that worksheet's task list. The
// task of a comment is reached through the comment reference and carries no ID of its own. Exported for review and
// not yet part of the registered reads.
const progress = {
  title: "string", createdDateTime: text, completedDateTime: text, percentComplete: number, priority: number,
} as const;
const taskSheet = {
  ...sheet, base: "worksheets/{worksheet-id}", ids: { ...shared.ids, "worksheet-id": "worksheetId" },
} as const;
const task = {
  base: taskSheet.base + "/tasks/{task-id}", ids: { ...taskSheet.ids, "task-id": "taskId" },
  args: { ...taskSheet.args, taskId: "guid" },
  example: { ...taskSheet.example, taskId: "00000000-0003-0000-0000-000000000000" },
  consumes: { ...taskSheet.consumes, taskId: {
    kind: "excel.task", from: ["excel.worksheet.tasks.list"], parents: ["driveId", "driveItemId", "worksheetId"] } },
} as const;
const commentTask = { ...remark, base: "comments/{comment-id}", ids: { ...shared.ids, "comment-id": "commentId" } } as const;
function preview(parent: Parent, tail: string, suffix: string, documentation: string, label: Label, description: string,
  terms: string, fields: Fields, produces?: { field: "id"; kind: "excel.task" }) {
  const path = item + parent.base + tail;
  return defineRead({
    ...shared, version: "beta", topic: "excel.comments", op: "excel." + suffix, label,
    description: description + " This uses a Microsoft preview endpoint that can change." + disclosure,
    terms: "excel workbook libro ブック " + terms, path, documentation, paging: suffix.endsWith(".list") ? "page" : "single",
    operationId: "beta:api/" + documentation + ".md#GET " + path.replace(/\{[^}]+\}/g, "{}"),
    ids: parent.ids, args: parent.args, example: parent.example, consumes: parent.consumes, fields,
    ...(produces ? { produces } : {}),
  });
}
export const tasks = Object.freeze([
  preview(taskSheet, "/tasks", "worksheet.tasks.list", "workbookworksheet-list-tasks",
    { en: "List tasks on a worksheet", es: "Ver tareas de una hoja", ja: "ワークシートのタスクを表示" },
    "List the title, dates, progress and priority of the comment tasks on one worksheet" + place,
    "worksheet tasks comments assigned hoja tareas comentarios ワークシート タスク コメント", { id: "guid", ...progress },
    { field: "id", kind: "excel.task" }),
  preview(task, "", "worksheet.task.get", "workbookdocumenttask-get",
    { en: "Get a worksheet task", es: "Ver una tarea de una hoja", ja: "ワークシートのタスクを取得" },
    "Get the title, dates, progress and priority of one comment task on a worksheet" + place,
    "worksheet task comment assigned hoja tarea comentario ワークシート タスク コメント", { id: "guid", ...progress }),
  preview(commentTask, "/task", "comment.task.get", "workbookdocumenttask-get",
    { en: "Get the task of a comment", es: "Ver la tarea de un comentario", ja: "コメントのタスクを取得" },
    "Get the title, dates, progress and priority of the task attached to one comment" + place,
    "comment task assigned comentario tarea コメント タスク", progress),
]);

// One calculator per listed function, at full arity. The body holds the named values and nothing else, so a call
// cannot name a cell, a range, a formula or another function. The workbook only hosts the calculation, under the
// same file checks and unsaved session as the list reads. A failed calculation returns a fixed marker in place of
// the service's error text. Labels and terms keep the pinned function name as written.
export type Family = {
  input: (key: string) => "number" | "boolean" | "text"; result: (name: string) => "number" | "boolean" | "string";
  given: string; carried: string; topic?: string; note?: string; terms?: string; local?: (key: string) => string;
};

// Where a calculator is hosted. The route, the names, the file bindings and the closing disclosure differ by place,
// and the function, its arguments, its body and its result never do.
export type Place = {
  base: Pick<ReadSpec, "source" | "revision" | "scope" | "target" | "effect" | "version" | "consumes"> &
    { workbook: true; example: Record<string, string>; args: Record<string, "driveId" | "driveItemId">; ids: Record<string, string> };
  path: string; op: string; operationId: string; host: string; disclosure: string;
  label: (name: string) => { en: string; es: string; ja: string };
};
const own: Place = {
  base: shared, path: item + "functions/", op: "excel.functions.",
  operationId: "v1.0:resources/workbook.md#POST /me/drive/items/{}/workbook/functions/",
  host: "An Excel workbook in your work or school OneDrive", disclosure,
  label: name => ({ en: "Calculate " + name, es: "Calcular " + name, ja: name + " を計算" }),
};

// A text example that every text argument accepts. It is a word, a Roman numeral and never starts like a formula.
const sample: Record<string, string> = { fromUnit: "m", toUnit: "ft", suffix: "i", decimalSeparator: ".", groupSeparator: "," };
const written = (key: string) => sample[key] ?? (key.startsWith("inumber") ? "3+4i" : key === "number" ? "101" : "MIX");

export function calculatorSpec(name: string, keys: readonly string[], family: Family, place: Place = own): ReadSpec {
  const kind = family.input;
  const local = family.local ?? (key => key);
  return {
    ...place.base, topic: family.topic ?? "excel.functions", method: "POST", paging: "single", op: place.op + name,
    label: place.label(name),
    description: "Calculate the Excel worksheet function " + name + " from the " + family.given + " you give for " +
      keys.map(local).join(", ") + ". " + place.host + " only hosts the calculation. The request" +
      " carries those " + family.carried + " alone and names no cell, range or formula, so it sends no edit to the" +
      " workbook." + (family.note ?? "") + place.disclosure,
    terms: "excel worksheet function calculate " + name + " función calcular hoja 関数 計算 ワークシート" + (family.terms ?? ""),
    path: place.path + name, documentation: "workbook",
    operationId: place.operationId + name,
    sideEffectFree: "Evaluate only explicit scalar arguments in a non-persistent workbook session.",
    example: { ...place.base.example, ...Object.fromEntries(keys.map(key =>
      [local(key), kind(key) === "number" ? 1 : kind(key) === "text" ? written(key) : true])) },
    args: { ...place.base.args, ...Object.fromEntries(keys.map(key => [local(key), kind(key)] as const)) },
    body: Object.fromEntries(keys.map(key => [key, local(key)])),
    fields: { value: { nullable: family.result(name) }, error: { nullable: "string" } },
  };
}
const calculator = (entry: Signature) => defineRead(calculatorSpec(...entry));

// One entry per reviewed function. It names the function, its ordered arguments and how its family types them.
export type Signature = readonly [name: string, keys: readonly string[], family: Family];
const numeric = Object.entries(numericFunctions).map(([name, keys]): Signature =>
  [name, keys, { input: () => "number", result: () => "number", given: "numbers", carried: "numbers" }]);
export const calculations = Object.freeze(numeric.map(calculator));

// Calculators with a true or false argument or result. The arguments named cumulative, noSwitch and logical take
// true or false, and isEven, isOdd and not answer with true or false. Everything else is a plain number. They are
// built and checked like the numeric calculators. They are candidates listed apart from the reads below, and the
// application release pins select which of them are offered.
const logical = Object.entries(booleanFunctions).map(([name, keys]): Signature =>
  [name, keys, {
    input: key => ["cumulative", "noSwitch", "logical"].includes(key) ? "boolean" : "number",
    result: () => ["isEven", "isOdd", "not"].includes(name) ? "boolean" : "number",
    given: "numbers and true or false values", carried: "values",
  }]);
export const booleanCalculations = Object.freeze(logical.map(calculator));

// Calculators over date and time serial numbers. Every argument and result is a plain number, except calcMethod,
// which takes true or false. A serial number counts days in the date system of the hosting workbook, so each
// description says that the same number can name another day elsewhere. days360 is left out here, because its
// third argument has a name that a caller cannot pass, and it is built on its own below. They are candidates listed
// apart from the reads below, and the application release pins select which of them are offered.
const dateNote = " Dates and times are serial numbers counted in the date system of that workbook, which starts in 1900 or" +
  " in 1904, so the same number can mean a different day in another workbook.";
const dated = Object.entries(dateFunctions).filter(([name]) => name !== "days360")
  .map(([name, keys]): Signature => {
    const flagged = keys.includes("calcMethod");
    return [name, keys, {
      input: key => key === "calcMethod" ? "boolean" : "number", result: () => "number",
      given: flagged ? "numbers and true or false values" : "numbers", carried: flagged ? "values" : "numbers",
      topic: "excel.functions.dates", terms: " date time serial fecha hora 日付 時刻",
      note: dateNote,
    }];
  });
export const dateCalculations = Object.freeze(dated.map(calculator));

// days360 counts the days between two dates on a 360-day year. The service names its third argument method, a
// name no caller argument may carry, so this one calculator takes it as european and sends it under the service
// name. It is true or false and nothing else. It stays apart from the other date calculators, and no
// registry lists it until it is reviewed.
export const dayCountSignature: Signature = ["days360", dateFunctions.days360 ?? [], {
  input: key => key === "method" ? "boolean" : "number", result: () => "number",
  local: key => key === "method" ? "european" : key,
  given: "numbers and true or false value", carried: "values",
  topic: "excel.functions.dates", terms: " date time serial fecha hora 日付 時刻 30/360 european",
  note: " Give european as true to count with the European 30/360 method, or as false to count with the US (NASD)" +
    " method." + dateNote,
}];
export const dayCountCalculation = calculator(dayCountSignature);

// Calculators that take or return one piece of text. The listed text arguments are short typed text and every
// other argument is a plain number. The text travels to the service as written, and text that starts like a
// formula is refused before any request. A text result is returned as plain text of bounded length. They are
// candidates listed apart from the reads below, and the application release pins select which of them are offered.
const textual = Object.entries(textFunctions).map(([name, pin]): Signature => {
  const mixed = pin.text.length > 0 && pin.text.length < pin.keys.length;
  return [name, pin.keys, {
    input: key => pin.text.includes(key) ? "text" : "number",
    result: () => pin.result === "text" ? "string" : pin.result,
    given: mixed ? "text and numbers" : pin.text.length ? "text" : "numbers",
    carried: pin.text.length ? "values" : "numbers",
    topic: "excel.functions.text", terms: " text string texto cadena 文字列 テキスト",
    note: (pin.text.length ? " The text you give is sent to Microsoft as written, and text that starts with =, +, - or" +
      " @ is refused." : "") + (pin.result === "text" ? " The answer is text and can follow the regional settings of" +
      " that workbook." : ""),
  }];
});
export const textCalculations = Object.freeze(textual.map(calculator));

// Every reviewed signature above except days360, in the order numeric, true or false, date and text.
export const typedSignatures: readonly Signature[] = Object.freeze([...numeric, ...logical, ...dated, ...textual]);

export const reads = Object.freeze([listWorksheets, listTables, listNames, ...selections, ...calculations]);
