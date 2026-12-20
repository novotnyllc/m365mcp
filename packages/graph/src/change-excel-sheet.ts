import { createHash } from "node:crypto";
import { z } from "zod";
import { check } from "./changes/documents-target.ts";
import { homeSelect } from "./changes/documents-home.ts";
import { identifiers } from "./projection.ts";
import { referenceExample, referencePattern } from "./references.ts";
import { workbookHelpers } from "./workbook.ts";

const op = "excel.worksheets.add";
const scope = "Files.ReadWrite";
const path = "/me/drive/items/{driveItem-id}/workbook/worksheets";
const operationId = "v1.0:api/worksheetcollection-add.md#POST /me/drive/items/{}/workbook/worksheets/add";
const consumes = Object.freeze({
  driveId: Object.freeze({ kind: "files.drive", from: Object.freeze(["files.drives.list"]) }),
  driveItemId: Object.freeze({ kind: "files.driveItem",
    from: Object.freeze(["files.drive.root.children.list", "files.drive.item.children.list", "files.drive.root.byName.get"]),
    parents: Object.freeze(["driveId"]) }),
});
const reference = (key: keyof typeof consumes) =>
  z.string().regex(referencePattern).describe("Reference from " + consumes[key].from.join(" or "));
const schema = z.strictObject({
  driveId: reference("driveId"), driveItemId: reference("driveItemId"),
  name: z.string().regex(/^[A-Za-z][A-Za-z0-9_]{0,30}$/).refine(s => !/^history$/i.test(s)),
});
const args = z.toJSONSchema(schema);
const common = { authority: op, target: "me", scope, version: "v1.0" } as const;
const fields = ["id", "name", "position", "visibility"];
const list = Object.freeze({
  ...common, id: op + ".preflight", role: "preflight" as const, consumer: operationId, method: "GET" as const,
  operationId: "v1.0:api/workbook-list-worksheets.md#GET /me/drive/items/{}/workbook/worksheets",
  path, documentation: "workbook-list-worksheets", effect: "read" as const, paging: "page" as const,
  projection: JSON.stringify(fields), preconditions: JSON.stringify({ consumes, maxSheets: 32, complete: true }),
});
const preflights = Object.freeze([list]);
const transport = Object.freeze({
  ...common, id: op, operationId, role: "change" as const, method: "POST" as const, paging: "single" as const,
  documentation: "worksheetcollection-add", path: path + "/add", effect: "write" as const,
  projection: JSON.stringify(fields),
  preconditions: JSON.stringify({ guard: "newWorksheet", args, consumes, status: 201, fields: ["name"], metadata: homeSelect,
    workbookHelpers: workbookHelpers(operationId, op).slice(0, 1), preflights }),
});
const label = Object.freeze({
  en: "Add an Excel worksheet", es: "Agregar una hoja de Excel", ja: "Excel のワークシートを追加",
});
const guidance = Object.freeze({
  consequence: "Excel will save one new blank, visible worksheet. Current and future workbook readers can see it. Formulas may recalculate and automation may run. Others can edit the workbook after the final check. There is no undo here.",
  reconcile: "Check the workbook for this sheet in Excel. Do not retry while the outcome is uncertain. Any new request requires fresh approval.",
  changed: "The workbook or its sheets changed. Read it again and review a new proposal.",
});
const right = Object.freeze({
  id: op, revision: "1", effect: transport.effect, label: label.en, scopes: Object.freeze([scope]),
  limits: createHash("sha256").update(JSON.stringify([1, transport, guidance, label.en])).digest("base64url"),
  description: "Add one blank worksheet with a new name in your own business OneDrive workbook. The Microsoft permission can also change files.",
});
const result = "{intentId:string,status:string,approvalUrl?:string,guidance?:string}";
const operation = Object.freeze({
  op, right: op, topic: "excel.worksheets", source: "Excel", label, effect: transport.effect, args, result,
  terms: "excel workbook add create blank sheet tab agregar crear hoja pestaña ブック シート 作成 追加",
  example: { driveId: referenceExample, driveItemId: referenceExample, name: "Forecast" },
  signature: op + "(driveId:string,driveItemId:string,name:string) -> " + result,
});

export const addition = Object.freeze({ schema, consumes, right, operation, transport, guidance, preflights });

const row = z.strictObject({
  id: identifiers.bracedGuid, name: z.string().min(1).max(31), position: z.int().nonnegative().max(31),
  visibility: z.enum(["Visible", "Hidden", "VeryHidden"]),
  "@odata.id": z.string().optional(), "@odata.context": z.string().optional(),
  "@odata.type": z.literal("#microsoft.graph.workbookWorksheet").optional(),
});
const page = z.strictObject({ value: z.array(row).min(1).max(32), "@odata.context": z.string().optional() });

// No continuation and no inferred uniqueness from a partial result. Keep the
// other sheet names out of approval storage, including names of hidden tabs.
export async function newWorksheet(name: string, get: (path: string, fields: readonly string[]) => Promise<unknown>) {
  async function inventory() {
    const rows = page.parse(await get(list.path, fields)).value.sort((a, b) => a.position - b.position);
    check(rows.every((r, i) => r.position === i) && new Set(rows.map(r => r.id.toLowerCase())).size === rows.length);
    return rows.map(({ id, name, visibility }) => ({ id, name, visibility }));
  }
  const before = await inventory();
  check(before.length < 32 && !before.some(r => r.name.normalize("NFKC").toLowerCase() === name.toLowerCase()));
  return {
    sheet: name, payload: { name }, fields: [],
    evidence: { inventory: createHash("sha256").update(JSON.stringify(before)).digest("base64url") },
    async corroborate(data: unknown) {
      const created = row.parse(data);
      check(created.visibility === "Visible" && created.name === name &&
        !before.some(r => r.id.toLowerCase() === created.id.toLowerCase()));
      const after = await inventory();
      const match = after[created.position];
      check(match?.id === created.id && match.name === name && match.visibility === "Visible" &&
        JSON.stringify(after.filter(r => r !== match)) === JSON.stringify(before));
    },
  };
}
