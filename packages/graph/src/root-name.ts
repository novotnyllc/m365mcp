import { z } from "zod";
import type { ReadSpec } from "./contracts.ts";
import { GraphError, object } from "./mail.ts";

// A simple basename and one supported extension. Never interpret a path,
// percent escapes, drive aliases, device names or special OneDrive names.
export const rootName = z.string()
  .regex(/^[A-Za-z0-9](?:[A-Za-z0-9 _-]{0,78}[A-Za-z0-9_-])?\.(?:txt|docx|pptx|xlsx)$/i)
  .regex(/^(?!(?:con|prn|aux|nul|com[0-9]|lpt[0-9])\.)/i).regex(/^(?!.*_vti_)/i);

export function rootNameSegment(value: unknown) {
  const parsed = rootName.safeParse(value);
  return parsed.success ? encodeURIComponent(parsed.data) : undefined;
}

export function exactRootName(row: unknown, requested: unknown) {
  return object(row) && rootName.safeParse(requested).success && row.name === requested;
}

const pin = {
  op: "files.drive.root.byName.get", topic: "files.drive", revision: "1", scope: "Files.Read", target: "drives",
  effect: "read", version: "v1.0", method: "GET", path: "/drives/{drive-id}/root:/{item-path}",
  operationId: "v1.0:api/driveitem-get.md#GET /drives/{}/root:/{}", documentation: "driveitem-get",
  paging: "single", args: { driveId: "driveId", driveItemId: "driveItemId", name: "text" }, ids: { "drive-id": "driveId" },
  consumes: { driveId: { kind: "files.drive", from: ["files.drives.list"] },
    driveItemId: { kind: "files.driveRoot", from: ["files.drive.root.get"], parents: ["driveId"] } },
  localItem: true, fileEvidence: true, matchArgs: { "parentReference.driveId": "driveId", "parentReference.id": "driveItemId" },
  produces: { field: "id", kind: "files.driveItem" }, fields: { id: "driveItemId", name: "string", size: "number" },
} as const;

export const namedRoot = pin.op;
export function rootNameSpec() { return structuredClone(pin); }

// The root reference is checked, never substituted into the name slot.
export function rootNamePolicy(spec: ReadSpec, bound: Set<string>) {
  const sheets = spec.op === "excel.worksheets.list" && spec.method === "GET" && spec.version === "v1.0" &&
    spec.workbook && spec.path === "/me/drive/items/{driveItem-id}/workbook/worksheets" &&
    spec.operationId === "v1.0:api/workbook-list-worksheets.md#GET /me/drive/items/{}/workbook/worksheets" &&
    spec.documentation === "workbook-list-worksheets" && spec.produces?.kind === "excel.worksheet" &&
    spec.produces.field === "id" && !spec.skipSelect && !spec.skipTop && spec.scope === "Files.ReadWrite" &&
    JSON.stringify(spec.fields) === JSON.stringify({ id: "bracedGuid", name: "string", position: "number", visibility: "string" });
  if (!sheets && Object.values(spec.consumes ?? {}).some(rule => rule.from.includes(namedRoot)) &&
      !["files.drive.item.get", "files.textRange", "files.document.docx", "files.document.pptx", "files.document.xlsx"].includes(spec.op)) {
    throw new Error("Invalid exact file consumer");
  }
  if (spec.op !== namedRoot && !spec.path.includes("root:") && !spec.path.includes("{item-path}") &&
      !Object.values(spec.consumes ?? {}).some(rule => rule.kind === "files.driveRoot")) return false;
  const { label: _label, description: _description, terms: _terms, example: _example, source: _source, ...wire } = spec;
  if (Object.keys(wire).length !== Object.keys(pin).length ||
      !Object.entries(pin).every(([key, value]) => JSON.stringify(Reflect.get(wire, key)) === JSON.stringify(value))) {
    throw new Error("Invalid root name contract");
  }
  bound.add("driveItemId");
  bound.add("name");
  return true;
}

export function namedSegment(value: unknown) {
  const segment = rootNameSegment(value);
  if (!segment) throw new GraphError("invalid_arguments");
  return segment;
}
