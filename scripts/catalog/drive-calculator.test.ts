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

test("the held drive candidates compile independently without enrolling new rights", async () => {
  const { driveCalculations } = await import("../../packages/graph/src/reads/excel-drive-functions.ts");
  const { defineRead } = await import("../../packages/graph/src/contracts.ts");
  const { evidenceReads } = await import("../../packages/graph/src/registry.ts");
  const { trustedReads } = await import("./resolution.ts");
  assert(!evidenceReads.some(read => read.transport.operationId.startsWith(driveAction)));
  const direct = trustedReads(driveCalculations.map(defineRead));
  assert.equal(direct.length, 231);
  for (const transport of direct) {
    assert(driveCalculation(transport));
    assert.notEqual(transport.operationId, driveAction + "days360");
  }
});

test("Excel DELTA does not claim grouped drive change feeds", async () => {
  const { driveCalculations } = await import("../../packages/graph/src/reads/excel-drive-functions.ts");
  const { defineRead } = await import("../../packages/graph/src/contracts.ts");
  const spec = driveCalculations.find(s => s.op === "excel.drive.functions.delta");
  assert(spec);
  const { transport } = defineRead(spec);
  const grouped = ["/drives/{drive-id}/items/{driveItem-id}/delta()", "/drives/{drive-id}/items/{driveItem-id}/delta(token='{token}')",
    "/drives/{drive-id}/list/items/delta()", "/drives/{drive-id}/list/items/delta(token='{token}')"];
  const row = { ...source, id: "v1.0:" + transport.operationId, operationId: transport.operationId, path: transport.path, grouped };
  const names = new Set(["delta"]);
  assert.equal(driveClaim(transport, row, names).proof.sourceId, row.id);
  assert.throws(() => driveClaim(transport, { ...row, grouped: [] }, names));
  for (const path of grouped) assert.throws(() => driveClaim(transport, { ...row, path }, names));
});

test("a beta comparison requires beta selector, permissions and three independent helper proofs", () => {
  const beta = { ...source, version: "beta", id: "beta:" + operationId };
  const names = new Set(["abs"]);
  assert.throws(() => driveClaim(t, source, names, "beta"));
  assert.throws(() => driveClaim(t, { ...beta, path: "/me/drive/items/{driveItem-id}/workbook/functions/abs" }, names, "beta"));
  const claim = driveClaim(t, beta, names, "beta");
  assert.equal(claim.proof.kind, "alternate");
  assert.equal(claim.proof.version, "beta");
  assert.equal(claim.proof.transportId, id);
  const pages = new Map([[drivePage(beta.id), [t.scope]]]);
  const rows = new Map([[beta.id, { source: claim.source, group: { effect: "calculate", status: "review" } }]]);
  const helpers = binding.workbookHelpers.map((h, i) => {
    const key = "beta:" + h.operationId;
    const page = "beta:api/" + h.documentation + ".md";
    pages.set(page, [t.scope]);
    if (i) pages.set(page + "#" + key, [t.scope]);
    rows.set(key, { source: { ...claim.source, id: key, operationId: h.operationId, topic: i ? "Excel" : "Files",
      method: h.method, path: h.path, documentation: [h.documentation] },
    group: { effect: i === 0 ? "read" : i === 1 ? "create session" : "close session", status: "review" } });
    return key;
  });
  const check = () => driveWorkbookProof(t, key => rows.get(key), pages, "beta");
  assert.deepEqual(check(), helpers);
  for (const key of pages.keys()) {
    const missing = new Map(pages);
    missing.delete(key);
    missing.set(key.replaceAll("beta:", "v1.0:"), [t.scope]);
    assert.throws(() => driveWorkbookProof(t, id => rows.get(id), missing, "beta"));
  }
});
