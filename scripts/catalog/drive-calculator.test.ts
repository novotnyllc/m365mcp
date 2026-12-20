import assert from "node:assert/strict";
import test from "node:test";
import { driveHelpers } from "../../packages/graph/src/workbook-drive.ts";
import type { Source } from "./families.ts";
import { driveAction, driveFunctions, verifyDriveAction, verifyDriveDocumentation } from "./provenance-drive-calculators.ts";
import { driveCalculation, driveClaim, drivePage } from "./resolution-drive-calculators.ts";
import { driveWorkbookProof } from "./resolution-drive-workbook.ts";
import type { Transport } from "./resolution.ts";

const id = "excel.drive.functions.abs";
const operationId = driveAction + "abs";
const path = driveFunctions + "abs";
const args = { driveId: "driveId", driveItemId: "driveItemId", number: "number" };
const consumes = { driveId: { kind: "files.drive", from: ["files.drives.list"] },
  driveItemId: { kind: "files.driveItem", from: ["files.drive.root.children.list", "files.drive.item.children.list"],
    parents: ["driveId"] } };
const binding = { args, consumes, ids: { "drive-id": "driveId", "driveItem-id": "driveItemId" },
  body: { number: "number" }, workbookHelpers: driveHelpers(operationId, id) };
const t: Transport = { id, operationId, path, authority: id, target: "drives", method: "POST",
  documentation: "workbook", version: "v1.0", scope: "Files.ReadWrite", effect: "read", paging: "single",
  preconditions: JSON.stringify(binding), projection: JSON.stringify({ value: { nullable: "number" }, error: { nullable: "string" } }),
  sideEffectFree: "Evaluate only explicit scalar arguments in a non-persistent workbook session." };
const source: Source = { kind: "operation", id: "v1.0:" + operationId, version: "v1.0", operationId, path, body: true,
  method: "POST", selector: "drives", grouped: [], unusual: false, scopes: [], documentation: [],
  parameters: ["drive-id", "driveItem-id"], topic: "Excel", subgroup: "workbook/abs" };

test("the default selector and unrelated authorities cannot authorize a supplied drive calculator", () => {
  const names = new Set(["abs"]);
  const claim = driveClaim(t, source, names);
  assert.equal(claim.proof.kind, "selected");
  assert.equal(claim.proof.sourceId, source.id);
  assert.throws(() => driveClaim(t, source, new Set()));
  for (const patch of [{ version: "beta" }, { body: false }, { path: "/me/drive/items/{driveItem-id}/workbook/functions/abs" },
    { selector: "me" }, { parameters: ["driveItem-id"] }, { scopes: ["Files.Read"] }]) {
    assert.throws(() => driveClaim(t, { ...source, ...patch }, names));
  }
  for (const patch of [{ path: path.replace("/drives/{drive-id}", "/me/drive") }, { authority: "excel.functions.abs" },
    { method: "GET" }, { scope: "Files.ReadWrite.All" }, { version: "beta" as const }, { effect: "write" }]) {
    assert.throws(() => driveCalculation({ ...t, ...patch }));
  }
  for (const patch of [{ args: { ...args, number: "a1" } }, { body: { number: "driveId" } },
    { ids: { "driveItem-id": "driveItemId" } }, { consumes: { ...consumes, driveId: { kind: "files.drive", from: ["files.teams.libraries"] } } },
    { consumes: { ...consumes, driveItemId: { ...consumes.driveItemId, parents: [] } } },
    { workbookHelpers: driveHelpers(operationId, "excel.functions.abs") },
    { workbookHelpers: binding.workbookHelpers.map(h => h.body ? { ...h, body: { persistChanges: true } } : h) }]) {
    assert.throws(() => driveCalculation({ ...t, preconditions: JSON.stringify({ ...binding, ...patch }) }));
  }
  const lookup = () => ({ source: claim.source, group: { effect: "calculate", status: "review" } });
  assert.throws(() => driveWorkbookProof(t, lookup, new Map([["v1.0:api/workbook.md", [t.scope]]])), /unproven/);
  assert.throws(() => driveWorkbookProof(t, lookup, new Map([[drivePage(source.id), [t.scope]]])), /drives.GetItems/);
  assert.throws(() => verifyDriveDocumentation(() => "", new Map()));
});

test("a POST signature must bind the workbookFunctions model and both drive URL parameters", () => {
  const graph = ['<Action Name="abs" IsBound="true">', '<Parameter Name="bindparameter" Type="graph.workbookFunctions" />',
    '<Parameter Name="number" Type="graph.Json" />', '<ReturnType Type="graph.workbookFunctionResult" />', "</Action>"].join("\n");
  const post = { operationId, "x-ms-docs-operation-type": "action",
    requestBody: { required: true, content: { "application/json": { schema: { type: "object", properties: { number: {} } } } } },
    responses: { "2XX": { content: { "application/json": { schema: { anyOf: [
      { $ref: "#/components/schemas/microsoft.graph.workbookFunctionResult" }, { type: "object", nullable: true },
    ] } } } } } };
  const parameters = ["drive", "driveItem"].map(kind => ({ name: kind + "-id", in: "path", required: true,
    schema: { type: "string" }, "x-ms-docs-key-type": kind }));
  assert.equal(verifyDriveAction(graph, "abs", { post, parameters }), "abs");
  for (const field of ["graph.workbookFunctions", "graph.Json", "graph.workbookFunctionResult", "number"]) {
    assert.throws(() => verifyDriveAction(graph.replace(field, "other"), "abs", { post, parameters }));
  }
  assert.throws(() => verifyDriveAction(graph, "abs", { post, parameters: parameters.slice(1) }));
  assert.throws(() => verifyDriveAction(graph, "abs", { post: { ...post, "x-ms-pageable": {} }, parameters }));
});
