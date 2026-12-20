import { defineRead } from "../contracts.ts";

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
  example: { driveId: "b!ISJs1WRro0y0EWgkUYcktDa0mE8zSlFEqFzqRn70Zwp1CEtDEBZgQICPkRbil_5Z", driveItemId: "01ABCDEF" },
  args: { driveId: "driveId", driveItemId: "driveItemId" }, ids: { "driveItem-id": "driveItemId" },
  consumes: {
    driveId: { kind: "files.drive", from: ["files.drives.list"] },
    driveItemId: {
      kind: "files.driveItem", from: ["files.drive.root.children.list", "files.drive.item.children.list"], parents: ["driveId"],
    },
  },
} as const;

// Worksheet IDs are brace-wrapped GUIDs. Cell content is never selected.
export const listWorksheets = defineRead({
  ...shared, op: "excel.worksheets.list",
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
export const listNames = defineRead({
  ...shared, op: "excel.names.list",
  label: { en: "List named items", es: "Ver nombres definidos", ja: "名前付きアイテムを表示" },
  description: "List the named items of an Excel workbook in your work or school OneDrive." + disclosure,
  terms: "excel workbook names named items ranges nombres definidos libro 名前 名前付き範囲 ブック",
  path: item + "names", documentation: "workbook-list-names",
  operationId: source + "workbook-list-names.md#GET /me/drive/items/{}/workbook/names",
  fields: { name: "string", type: "string", scope: "string", visible: "boolean" },
});

export const reads = Object.freeze([listWorksheets, listTables, listNames]);
