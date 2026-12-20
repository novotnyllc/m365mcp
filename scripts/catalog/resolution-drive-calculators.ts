import assert from "node:assert/strict";
import { driveHelpers } from "../../packages/graph/src/workbook-drive.ts";
import type { Source } from "./families.ts";
import { driveAction, driveFunctions } from "./provenance-drive-calculators.ts";
import { assertScalarBody } from "./provenance-functions.ts";
import type { Resolution, Transport } from "./resolution.ts";

export function driveCalculation(t: Transport) {
  if (!t.operationId.startsWith(driveAction)) return false;
  const name = t.operationId.slice(driveAction.length);
  assert(t.id === "excel.drive.functions." + name && t.path === driveFunctions + name && t.target === "drives",
    "invalid drive calculator authority or target");
  assertScalarBody(t, name);
  const { ids, consumes, workbookHelpers } = JSON.parse(t.preconditions);
  assert.deepEqual(ids, { "drive-id": "driveId", "driveItem-id": "driveItemId" });
  assert.deepEqual(consumes, {
    driveId: { kind: "files.drive", from: ["files.drives.list"] },
    driveItemId: { kind: "files.driveItem", from: ["files.drive.root.children.list", "files.drive.item.children.list"],
      parents: ["driveId"] },
  });
  assert.deepEqual(workbookHelpers, driveHelpers(t.operationId, t.id));
  return true;
}

export const drivePage = (id: string) => "v1.0:resources/workbook.md#" + id;

// Proof is local to a detached replay. The actual operation (not an invented
// /me alias) must be an unlinked POST in the signed-in user's own file chain.
export function driveClaim(t: Transport, source: Source | undefined, functions: ReadonlySet<string>) {
  assert(driveCalculation(t));
  const name = t.operationId.slice(driveAction.length);
  const sourceId = "v1.0:" + t.operationId;
  assert(functions.has(name) && source?.kind === "operation" && source.id === sourceId && source.version === "v1.0" &&
    source.operationId === t.operationId && source.path === t.path && source.selector === "drives" &&
    source.topic === "Excel" && source.method === "POST" && source.body &&
    !source.scopes.length && !source.documentation.length, "unexpected drive function source " + sourceId);
  // OAS groups Excel DELTA(number1, number2) with drive change feeds by
  // spelling. Pin those hints as drift evidence only. None is an alias.
  assert.deepEqual(source.grouped, name === "delta" ? [
    "/drives/{drive-id}/items/{driveItem-id}/delta()",
    "/drives/{drive-id}/items/{driveItem-id}/delta(token='{token}')",
    "/drives/{drive-id}/list/items/delta()",
    "/drives/{drive-id}/list/items/delta(token='{token}')",
  ] : []);
  assert.deepEqual(source.parameters, ["drive-id", "driveItem-id"]);
  const proof: Resolution = { ...t, sourceId, transportId: t.id, kind: "selected",
    reason: "Exact v1.0 " + name + " workbook action by drive and item ID. Excel resource Files.ReadWrite scope, " +
      "owned business drive, typed scalar JSON only, one nonpersistent session and no continuation." };
  return { proof, source: { ...source, documentation: [t.documentation], scopes: [t.scope] } };
}
