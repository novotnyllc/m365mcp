import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import test from "node:test";
import { numericFunctions } from "../../packages/graph/src/numeric-functions.ts";
import { functionEvidence, functionSchema, numericFunction } from "./provenance-functions.ts";
import type { Transport } from "./resolution.ts";

test("reviewed numeric names and ordered wire keys stay pinned independently of compiler changes", () => {
  const names = Object.keys(numericFunctions).sort().map(name => [name, numericFunctions[name]]);
  assert.equal(createHash("sha256").update(JSON.stringify(names)).digest("hex"),
    "9cac2f57392fcaa4e456953210c079a51d60fb019e71da078d1e2e515ab09641");
});

const signature = "drives.drive.items.driveItem.workbook.functions.abs";
const operation = {
  "x-ms-docs-operation-type": "action",
  requestBody: { required: true, content: { "application/json": { schema: { type: "object", properties: { number: {} } } } } },
  responses: { "2XX": { content: { "application/json": {
    schema: { anyOf: [{ $ref: "#/components/schemas/microsoft.graph.workbookFunctionResult" }] },
  } } } },
};

test("workbook signatures require exact names, JSON arguments and the function result", () => {
  assert.equal(functionSchema(signature, operation), "abs");
  assert.equal(functionSchema(signature + "ent", operation), undefined);
  assert.equal(functionSchema(signature.replace("abs", "isOdd"), operation), undefined);
  assert.throws(() => functionSchema(signature.replace("abs", "round"), operation), /argument names/);
  assert.throws(() => functionSchema(signature, { ...operation, responses: {} }), /function schema/);
  assert.throws(() => functionSchema(signature, { ...operation, "x-ms-docs-operation-type": "function" }), /signature/);
});

const binding = {
  args: { driveId: "driveId", driveItemId: "driveItemId", number: "number" },
  ids: { "driveItem-id": "driveItemId" }, body: { number: "number" }, consumes: {}, workbookHelpers: [],
};
const abs: Transport = {
  version: "v1.0", method: "POST", operationId: "v1.0:resources/workbook.md#POST /me/drive/items/{}/workbook/functions/abs",
  id: "excel.functions.abs", authority: "excel.functions.abs", path: "/me/drive/items/{driveItem-id}/workbook/functions/abs",
  target: "me", documentation: "workbook", scope: "Files.ReadWrite", effect: "read", paging: "single",
  sideEffectFree: "Evaluate only explicit scalar arguments in a non-persistent workbook session.",
  preconditions: JSON.stringify(binding), projection: JSON.stringify({ value: { nullable: "number" }, error: { nullable: "string" } }),
};

test("numeric bindings disallow different selectors, authorities, arbitrary text, formulas or extra input", () => {
  assert(numericFunction(abs));
  assert(!numericFunction({ ...abs, operationId: signature }));
  for (const change of [
    { path: abs.path.replace("/me/drive", "/drives/{drive-id}") }, { scope: "Files.Read" },
    { authority: "excel.functions.round" }, { method: "GET" }, { sideEffectFree: "" }, { paging: "page" },
    { projection: JSON.stringify({ value: "string" }) },
  ]) assert.throws(() => numericFunction({ ...abs, ...change }));
  for (const change of [
    { args: { ...binding.args, number: "string" } }, { body: { number: "driveId" } },
    { body: { number: "number", formula: "formula" } }, { query: { formula: "number" } },
  ]) assert.throws(() => numericFunction({ ...abs, preconditions: JSON.stringify({ ...binding, ...change }) }));
});

test("a resource template alone cannot establish a workbook function signature or delegation", () => {
  const syntax = "POST /me/drive/root/workbook/functions/{function-name}";
  const excel = "https://graph.microsoft.com/v1.0/me/drive/items/{id}/workbook/\n" +
    "https://graph.microsoft.com/v1.0/me/drive/root:/{item-path}:/workbook/\n* Files.ReadWrite (for read and write actions)";
  const workbook = syntax + " function argument(s) in the body using a JSON object";
  const usage = "invoke any workbook function " + syntax + " function arguments in the body using a JSON object";
  const practice = "POST https://graph.microsoft.com/v1.0/me/drive/items/{id}/workbook/functions/vlookup\n" +
    "Content-type: application/json\nworkbook-session-id: {session-id}";
  const pageScopes = new Map([["v1.0:api/workbook-createsession.md", ["Files.ReadWrite"]]]);
  const check = (a = excel, b = workbook, c = usage, d = practice, pages = pageScopes) =>
    functionEvidence({ sources: [], pageScopes: pages }, a, b, c, d);
  assert.throws(() => check(), /missing exact workbook signature/);
  assert.throws(() => check(excel.replace("items", "shared")), /incomplete/);
  assert.throws(() => check(excel, ""), /incomplete/);
  assert.throws(() => check(excel, workbook, ""), /incomplete/);
  assert.throws(() => check(excel, workbook, usage, ""), /incomplete/);
  assert.throws(() => check(excel, workbook, usage, practice, new Map()), /incomplete/);
});
