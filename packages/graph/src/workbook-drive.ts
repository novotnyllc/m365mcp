import type { ReadSpec } from "./contracts.ts";
import { exampleDriveId } from "./drive-example.ts";
import { addressSegment } from "./workbook-selection.ts";

export const driveItem = "/drives/{drive-id}/items/{driveItem-id}";
const root = driveItem + "/workbook/";
const worksheet = root + "worksheets/{workbookWorksheet-id}";
const table = root + "tables/{workbookTable-id}";
const action = "drives.drive.items.driveItem.workbook.";
const resource = "drives.items.workbook.";

export function driveHelpers(consumer: string, authority: string) {
  const base = { consumer, authority, scope: "Files.ReadWrite", version: "v1.0" };
  return [
    { ...base, operationId: "drives.GetItems", method: "GET", path: driveItem, documentation: "driveitem-get", body: null },
    { ...base, operationId: action + "createSession", method: "POST", path: root + "createSession",
      documentation: "workbook-createsession", body: { persistChanges: false } },
    { ...base, operationId: action + "closeSession", method: "POST", path: root + "closeSession",
      documentation: "workbook-closesession", body: null },
  ] as const;
}

// A separate issuer prevents reuse of a default-drive
// worksheet or table handle even when the provider IDs happen to match.
export function driveWorkbookSpecs(): ReadSpec[] {
  const base = {
    source: "Excel", topic: "excel.workbook", revision: "1", effect: "read", target: "drives",
    method: "GET", version: "v1.0", workbook: true, scope: "Files.ReadWrite", paging: "page",
    terms: "excel workbook worksheets tables libro ブック",
    description: "Read an Excel workbook on your own business drive in a temporary session without saving. " +
      "This requires Files.ReadWrite, which also permits file changes.",
    example: { driveId: exampleDriveId, driveItemId: "01ABCDEF" },
    args: { driveId: "driveId", driveItemId: "driveItemId" },
    ids: { "drive-id": "driveId", "driveItem-id": "driveItemId" },
    consumes: { driveId: { kind: "files.drive", from: ["files.drives.list"] },
      driveItemId: { kind: "files.driveItem", from: ["files.drive.root.children.list", "files.drive.item.children.list"],
        parents: ["driveId"] } },
  } as const;
  const sheetFields = { id: "bracedGuid", name: "string", position: "number", visibility: "string" } as const;
  const tableFields = { id: "id", name: "string", showHeaders: "boolean", showTotals: "boolean", style: "string" } as const;
  const parents = ["driveId", "driveItemId"];
  const sheet = {
    ...base, paging: "single", ids: { ...base.ids, "workbookWorksheet-id": "worksheetId" },
    example: { ...base.example, worksheetId: "{00000000-0001-0000-0000-000000000000}" },
    args: { ...base.args, worksheetId: "bracedGuid" },
    consumes: { ...base.consumes, worksheetId: { kind: "excel.drive.worksheet", from: ["excel.drive.worksheets"], parents } },
  } as const;
  return [
    { ...base, op: "excel.drive.worksheets", path: root + "worksheets", operationId: resource + "ListWorksheets",
      label: { en: "List sheets in a workbook from the file list", es: "Ver hojas de un libro de la lista de archivos", ja: "ファイル一覧から選んだブックのシート一覧" },
      documentation: "workbook-list-worksheets", fields: sheetFields, produces: { field: "id", kind: "excel.drive.worksheet" } },
    { ...base, op: "excel.drive.tables", path: root + "tables", operationId: resource + "ListTables",
      label: { en: "List tables in a workbook from the file list", es: "Ver tablas de un libro de la lista de archivos", ja: "ファイル一覧から選んだブックのテーブル一覧" },
      documentation: "table-list", fields: tableFields, produces: { field: "id", kind: "excel.drive.table" } },
    { ...sheet, op: "excel.drive.worksheet", path: worksheet, operationId: resource + "GetWorksheets",
      label: { en: "Check a sheet in a workbook from the file list", es: "Consultar una hoja de un libro de la lista de archivos", ja: "ファイル一覧から選んだブックのシートの詳細" },
      documentation: "worksheet-get", fields: sheetFields },
    { ...base, op: "excel.drive.table", paging: "single", path: table, operationId: resource + "GetTables",
      label: { en: "Check a table in a workbook from the file list", es: "Consultar una tabla de un libro de la lista de archivos", ja: "ファイル一覧から選んだブックのテーブルの詳細" },
      documentation: "table-get", fields: tableFields, example: { ...base.example, tableId: "99" },
      ids: { ...base.ids, "workbookTable-id": "tableId" }, args: { ...base.args, tableId: "id" },
      consumes: { ...base.consumes, tableId: { kind: "excel.drive.table", from: ["excel.drive.tables"], parents } } },
    { ...sheet, op: "excel.drive.range", topic: "excel.ranges", path: worksheet + "/" + addressSegment,
      label: { en: "Read a cell range in a workbook from the file list", es: "Leer un rango de un libro de la lista de archivos", ja: "ファイル一覧から選んだブックのセル範囲を読む" },
      operationId: action + "worksheets.workbookWorksheet.range-b0fa", documentation: "worksheet-range",
      args: { ...sheet.args, address: "a1" }, example: { ...sheet.example, address: "A1:B2" },
      fields: { address: "string", rowCount: "number", columnCount: "number", cellCount: "number",
        rowIndex: "number", columnIndex: "number", values: [["cell"]], text: [["string"]], formulas: [["cell"]], numberFormat: [["cell"]] } },
  ];
}

export function driveWorkbookPolicy(spec: ReadSpec, bound: Set<string>) {
  const match = driveWorkbookSpecs().find(entry => entry.op === spec.op);
  if (!match || JSON.stringify(match) !== JSON.stringify(spec)) throw new Error("Unreviewed drive workbook");
  if (match.op === "excel.drive.range") {
    bound.add("address");
    return "range" as const;
  }
}
