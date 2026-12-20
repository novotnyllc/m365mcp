import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import test from "node:test";
import { numericFunctions } from "../../packages/graph/src/numeric-functions.ts";
import { functionEvidence, functionSchema, scalarFunction } from "./provenance-functions.ts";
import { trustedReads, verifyPrerequisites, type Transport } from "./resolution.ts";
import { evidenceReads } from "../../packages/graph/src/registry.ts";
import { booleanCalculations, dateCalculations, textCalculations } from "../../packages/graph/src/reads/excel.ts";
import { verifyWorkbookChain } from "./resolution-workbook.ts";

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
    schema: { anyOf: [{ $ref: "#/components/schemas/microsoft.graph.workbookFunctionResult" }, { type: "object", nullable: true }] },
  } } } },
};

test("workbook signatures require exact names, JSON arguments and the function result", () => {
  assert.equal(functionSchema(signature, operation), "abs");
  assert.equal(functionSchema(signature + "ent", operation), undefined);
  assert.equal(functionSchema(signature.replace("abs", "isOdd"), operation), "isOdd");
  assert.equal(functionSchema(signature.replace("abs", "isText"), operation), undefined);
  assert.throws(() => functionSchema(signature.replace("abs", "round"), operation), /argument names/);
  const drift = structuredClone(operation);
  drift.responses["2XX"].content["application/json"].schema.anyOf.pop();
  assert.throws(() => functionSchema(signature, drift), /function result/);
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
  assert(scalarFunction(abs));
  assert(!scalarFunction({ ...abs, operationId: signature }));
  for (const change of [
    { path: abs.path.replace("/me/drive", "/drives/{drive-id}") }, { scope: "Files.Read" },
    { authority: "excel.functions.round" }, { method: "GET" }, { sideEffectFree: "" }, { paging: "page" },
    { projection: JSON.stringify({ value: "string" }) },
  ]) assert.throws(() => scalarFunction({ ...abs, ...change }));
  for (const change of [
    { args: { ...binding.args, number: "string" } }, { body: { number: "driveId" } },
    { body: { number: "number", formula: "formula" } }, { query: { formula: "number" } },
  ]) assert.throws(() => scalarFunction({ ...abs, preconditions: JSON.stringify({ ...binding, ...change }) }));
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

test("scalar Boolean functions use their exact flags, full argument order and closed result type", () => {
  for (const [name, params, output] of [
    ["not", { logical: "boolean" }, "boolean"],
    ["isEven", { number: "number" }, "boolean"],
    ["isOdd", { number: "number" }, "boolean"],
    ["norm_S_Dist", { z: "number", cumulative: "boolean" }, "number"],
    ["beta_Dist", { x: "number", alpha: "number", beta: "number", cumulative: "boolean", A: "number", B: "number" }, "number"],
    ["vdb", { cost: "number", salvage: "number", life: "number", startPeriod: "number", endPeriod: "number",
      factor: "number", noSwitch: "boolean" }, "number"],
  ] as const) {
    const detail = structuredClone(operation);
    const keys = Object.keys(params);
    const schema = detail.requestBody.content["application/json"].schema;
    Object.assign(schema, { properties: Object.fromEntries(keys.map(k => [k, {}])) });
    const id = signature.replace("abs", name);
    assert.equal(functionSchema(id, detail), name);
    Object.assign(schema.properties, { [keys[0]!]: { type: "string" } });
    assert.throws(() => functionSchema(id, detail), /parameter schema/);
    const args = { driveId: "driveId", driveItemId: "driveItemId", ...params };
    const body = Object.fromEntries(keys.map(k => [k, k]));
    const entry = { ...abs, id: "excel.functions." + name, authority: "excel.functions." + name,
      operationId: abs.operationId.replace("abs", name), path: abs.path.replace("abs", name),
      projection: JSON.stringify({ value: { nullable: output }, error: { nullable: "string" } }),
      preconditions: JSON.stringify({ ...binding, args, body }) };
    assert(scalarFunction(entry));
    assert.throws(() => scalarFunction({ ...entry, projection: JSON.stringify({ value: { nullable: "string" } }) }));
    for (const key of keys) {
      for (const kind of ["text", "a1", "workbookName", Reflect.get(args, key) === "number" ? "boolean" : "number"]) {
        assert.throws(() => scalarFunction({ ...entry,
          preconditions: JSON.stringify({ ...binding, body, args: { ...args, [key]: kind } }) }));
      }
    }
  }
});

test("date serial and text calculators require exact scalar types, outputs and selectors", () => {
  for (const [name, params, result] of [
    ["day", { serialNumber: "number" }, "number"],
    ["accrInt", { issue: "number", firstInterest: "number", settlement: "number", rate: "number",
      par: "number", frequency: "number", basis: "number", calcMethod: "boolean" }, "number"],
    ["exact", { text1: "text", text2: "text" }, "boolean"],
    ["decimal", { number: "text", radix: "number" }, "number"],
    ["mid", { text: "text", startNum: "number", numChars: "number" }, "string"],
    ["base", { number: "number", radix: "number", minLength: "number" }, "string"],
  ] as const) {
    const keys = Object.keys(params);
    const detail = structuredClone(operation);
    const schema = detail.requestBody.content["application/json"].schema;
    Object.assign(schema, { properties: Object.fromEntries(keys.map(k => [k, {}])) });
    const id = signature.replace("abs", name);
    assert.equal(functionSchema(id, detail), name);
    Object.assign(schema.properties, { [keys[0]!]: { type: "string" } });
    assert.throws(() => functionSchema(id, detail), /parameter schema/);
    const args = { driveId: "driveId", driveItemId: "driveItemId", ...params };
    const body = Object.fromEntries(keys.map(key => [key, key]));
    const entry = { ...abs, id: "excel.functions." + name, authority: "excel.functions." + name,
      operationId: abs.operationId.replace("abs", name), path: abs.path.replace("abs", name),
      projection: JSON.stringify({ value: { nullable: result }, error: { nullable: "string" } }),
      preconditions: JSON.stringify({ ...binding, args, body }) };
    assert(scalarFunction(entry));
    for (const key of keys) {
      const changed = { ...args, [key]: Reflect.get(args, key) === "number" ? "text" : "number" };
      assert.throws(() => scalarFunction({ ...entry, preconditions: JSON.stringify({ ...binding, args: changed, body }) }));
    }
    for (const patch of [{ path: entry.path.replace("/me/drive", "/drives/{drive-id}") }, { version: "beta" as const },
      { path: entry.path.replace("items/{driveItem-id}", "root:/{item-path}:") }, { scope: "Files.Read" },
      { projection: JSON.stringify({ value: { nullable: result === "string" ? "number" : "string" }, error: { nullable: "string" } }) },
      { preconditions: JSON.stringify({ ...binding, args, body: { ...body, range: "address" } }) }]) {
      assert.throws(() => scalarFunction({ ...entry, ...patch }));
    }
  }
  for (const name of ["now", "rept", "hyperlink", "dateValue", "workDay", "isText"]) {
    assert.equal(functionSchema(signature.replace("abs", name), operation), undefined);
  }
});

test("only DAYS360 binds the reserved wire key method to a local Boolean named european", () => {
  const body = { startDate: "startDate", endDate: "endDate", method: "european" };
  const args = { driveId: "driveId", driveItemId: "driveItemId", startDate: "number", endDate: "number", european: "boolean" };
  const check = (argumentsMap: object, bodyMap: object) => scalarFunction({ ...abs,
    id: "excel.functions.days360", authority: "excel.functions.days360", path: abs.path.replace("abs", "days360"),
    operationId: abs.operationId.replace("abs", "days360"),
    preconditions: JSON.stringify({ ...binding, args: argumentsMap, body: bodyMap }) });
  assert(check(args, body));
  assert.throws(() => check({ ...args, european: "number" }, body));
  assert.throws(() => check({ ...args, method: "boolean" }, body));
  assert.throws(() => check(args, { ...body, method: "method" }));
  assert.throws(() => check(args, { ...body, startDate: "european" }));
  assert.throws(() => scalarFunction({ ...abs, preconditions: JSON.stringify({ ...binding,
    args: { driveId: "driveId", driveItemId: "driveItemId", european: "number" }, body: { number: "european" } }) }));
});

test("each enrolled typed calculator has exact host, authority, argument shape and file issuers", () => {
  const registered = trustedReads(evidenceReads);
  verifyPrerequisites(registered);
  const registry = new Map(registered.map(t => [t.id, t]));
  const typed = [...booleanCalculations, ...dateCalculations, ...textCalculations];
  for (const t of trustedReads(typed)) {
    assert.deepEqual(registry.get(t.id), t);
    assert(scalarFunction(t));
    verifyWorkbookChain(t, registry);
    assert.equal(JSON.parse(t.preconditions).workbookHelpers.length, 3);
    assert.throws(() => scalarFunction({ ...t, path: t.path.replace("/me/drive/", "/drives/{drive-id}/") }));
  }
});
