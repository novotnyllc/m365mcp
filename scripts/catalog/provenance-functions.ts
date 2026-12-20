import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { dateFunctions } from "../../packages/graph/src/date-functions.ts";
import { textFunctions } from "../../packages/graph/src/text-functions.ts";
import { evidenceReads } from "../../packages/graph/src/registry.ts";
import { numericFunctions } from "../../packages/graph/src/numeric-functions.ts";
import { documentationSource, type Evidence } from "./families.ts";
import type { Transport } from "./resolution.ts";

// Names and wire keys come from the pinned v1.0 POST definitions. Graph's
// schema leaves argument values unconstrained. Only reviewed scalar inputs
// qualify in a non-persistent session on the signed-in user's own file.
// A separate list pins the complete signatures of functions with a Boolean
// input or output. Graph describes these properties as empty schemas. The
// scalar restrictions below are local choices, not provider type assertions.
const logical = new Map<string, readonly string[]>([
  ["beta_Dist", ["x", "alpha", "beta", "cumulative", "A", "B"]],
  ["binom_Dist", ["numberS", "trials", "probabilityS", "cumulative"]],
  ["chiSq_Dist", ["x", "degFreedom", "cumulative"]],
  ["expon_Dist", ["x", "lambda", "cumulative"]],
  ["f_Dist", ["x", "degFreedom1", "degFreedom2", "cumulative"]],
  ["gamma_Dist", ["x", "alpha", "beta", "cumulative"]],
  ["hypGeom_Dist", ["sampleS", "numberSample", "populationS", "numberPop", "cumulative"]],
  ["isEven", ["number"]], ["isOdd", ["number"]],
  ["logNorm_Dist", ["x", "mean", "standardDev", "cumulative"]],
  ["negBinom_Dist", ["numberF", "numberS", "probabilityS", "cumulative"]],
  ["norm_Dist", ["x", "mean", "standardDev", "cumulative"]],
  ["norm_S_Dist", ["z", "cumulative"]], ["not", ["logical"]],
  ["poisson_Dist", ["x", "mean", "cumulative"]],
  ["t_Dist", ["x", "degFreedom", "cumulative"]],
  ["vdb", ["cost", "salvage", "life", "startPeriod", "endPeriod", "factor", "noSwitch"]],
  ["weibull_Dist", ["x", "alpha", "beta", "cumulative"]],
]);
// These digests pin ordered wire names, the text argument subsets and result
// types independently from the graph compiler. Date inputs are workbook serial
// numbers, never ISO strings. Do not infer types from the empty OAS schemas.
function verifyTable(table: object, size: number, digest: string) {
  assert.equal(Object.keys(table).length, size);
  assert.equal(createHash("sha256").update(JSON.stringify(table)).digest("hex"), digest,
    "review workbook scalar signatures");
}
verifyTable(dateFunctions, 44, "a40579a3df04db8c63aa936b3e44b7a5c07c8366b7f3c9b14d084b084933f19e");
verifyTable(textFunctions, 54, "c75f1f2093ec5781c76f304d3fa81ebf54cc0f1a793f133b4a8a28075bc3e7ca");
const signatures = new Map([...Object.entries(numericFunctions), ...logical, ...Object.entries(dateFunctions),
  ...Object.entries(textFunctions).map(([name, spec]) => [name, spec.keys] as const)]);
assert.equal(signatures.size, 232, "review changes to scalar workbook functions");
const own = "/me/drive/items/{}/workbook/functions/";
const resource = "v1.0:resources/workbook.md";
const metadata = "drives.drive.items.driveItem.workbook.functions.";

function isRecord(value: unknown): value is Record<string, unknown> {
  return value !== null && typeof value === "object" && !Array.isArray(value);
}

function record(value: unknown) {
  assert(isRecord(value), "missing function schema");
  return value;
}

function jsonSchema(value: unknown) {
  const content = record(record(value).content);
  return record(record(content["application/json"]).schema);
}

export function functionSchema(operationId: string, detail: Record<string, unknown>) {
  if (!operationId.startsWith(metadata)) return;
  const name = operationId.slice(metadata.length);
  const keys = signatures.get(name);
  if (!keys) return;
  const body = record(detail.requestBody);
  const schema = jsonSchema(body);
  const choices = jsonSchema(record(detail.responses)["2XX"]).anyOf;
  assert(body.required === true && schema.type === "object" && detail["x-ms-docs-operation-type"] === "action" &&
    Array.isArray(choices) && choices.some(r => record(r).$ref === "#/components/schemas/microsoft.graph.workbookFunctionResult"),
  "changed workbook function signature");
  assert.deepEqual(choices, [{ $ref: "#/components/schemas/microsoft.graph.workbookFunctionResult" },
    { type: "object", nullable: true }], "changed workbook function result");
  assert.deepEqual(Object.keys(record(schema.properties)), keys, "changed workbook argument names");
  assert.deepEqual(schema.properties, Object.fromEntries(keys.map(k => [k, {}])), "changed scalar parameter schema");
  return name;
}

export function functionEvidence({ sources, functionNames, pageScopes }: Evidence,
  excel: string, workbook: string, usage: string, practice: string) {
  const syntax = "POST /me/drive/root/workbook/functions/{function-name}";
  assert(excel.includes("https://graph.microsoft.com/v1.0/me/drive/items/{id}/workbook/") &&
    excel.includes("https://graph.microsoft.com/v1.0/me/drive/root:/{item-path}:/workbook/") &&
    excel.includes("* Files.ReadWrite (for read and write actions)") &&
    workbook.includes(syntax) && workbook.includes("function argument(s) in the body using a JSON object") &&
    usage.includes("invoke any workbook function") && usage.includes(syntax) &&
    usage.includes("function arguments in the body using a JSON object") &&
    practice.includes("POST https://graph.microsoft.com/v1.0/me/drive/items/{id}/workbook/functions/vlookup\n" +
      "Content-type: application/json\nworkbook-session-id: {session-id}") &&
    pageScopes.get("v1.0:api/workbook-createsession.md")?.includes("Files.ReadWrite"), "incomplete workbook location or session evidence");
  const operations = new Map(sources.map(s => [s.id, s]));
  const calculators = new Map(evidenceReads.map(r => [r.transport.id, r.transport]));
  return Array.from(signatures).flatMap(([name, keys]) => {
    const operation = operations.get("v1.0:" + metadata + name);
    assert(functionNames?.has(name) && operation?.kind === "operation" && operation.method === "POST" &&
      operation.path === "/drives/{drive-id}/items/{driveItem-id}/workbook/functions/" + name &&
      operation.operationId === metadata + name && operation.version === "v1.0" && operation.topic === "Excel" && operation.body,
    "missing exact workbook signature " + name);
    // A verified signature only gets an own-drive source if its exact
    // local scalar calculator exists in the workbook read set.
    const calculator = calculators.get("excel.functions." + name);
    if (!calculator && !Object.hasOwn(numericFunctions, name)) return [];
    assert(calculator && scalarFunction(calculator), "missing pinned workbook calculator " + name);
    const request = "POST " + own + name;
    const source = documentationSource("v1.0", "workbook", ["Files.ReadWrite"], { request, topic: "Excel", subgroup: "functions" });
    return { source: { ...source, id: resource + "#" + request }, signature: operation.id, keys,
      references: [resource, "v1.0:resources/excel.md", "concepts/excel-use-functions.md", "concepts/workbook-best-practice.md",
        "v1.0:api/workbook-createsession.md"] };
  });
}

export function scalarFunction(t: Transport) {
  if (!t.operationId.startsWith(resource + "#POST " + own)) return false;
  const name = t.operationId.slice((resource + "#POST " + own).length);
  assert(t.id === "excel.functions." + name && t.target === "me" &&
    t.path === "/me/drive/items/{driveItem-id}/workbook/functions/" + name, "unreviewed workbook selector");
  assertScalarBody(t, name);
  assert.deepEqual(JSON.parse(t.preconditions).ids, { "driveItem-id": "driveItemId" });
  return true;
}

// Shared only at the scalar signature layer. Each reader must independently
// attest its selector, source identity, delegated scope and file issuers.
export function assertScalarBody(t: Transport, name: string) {
  const keys = signatures.get(name);
  assert(keys && t.authority === t.id && t.method === "POST" &&
    t.version === "v1.0" && t.documentation === "workbook" && t.scope === "Files.ReadWrite" &&
    t.effect === "read" && t.paging === "single" &&
    t.sideEffectFree === "Evaluate only explicit scalar arguments in a non-persistent workbook session.",
  "unreviewed workbook function");
  const binding = JSON.parse(t.preconditions);
  assert.deepEqual(Object.keys(binding).sort(), ["args", "body", "consumes", "ids", "workbookHelpers"]);
  const { body, args } = binding;
  assert.deepEqual(Object.keys(record(body)), keys, "changed workbook request order");
  // Only DAYS360 uses a reserved wire key. Keep its local flag distinct from
  // both the actual HTTP method and every other calculator's argument names.
  const local = (key: string) => name === "days360" && key === "method" ? "european" : key;
  assert.deepEqual(body, Object.fromEntries(keys.map(k => [k, local(k)])), "unreviewed function argument binding");
  const text = textFunctions[name];
  const inputs = keys.map(k => {
    const flag = logical.has(name) && ["cumulative", "noSwitch", "logical"].includes(k) ||
      dateFunctions[name] && ["calcMethod", "method"].includes(k);
    return [local(k), flag ? "boolean" : text?.text.includes(k) ? "text" : "number"];
  });
  const result = text ? (text.result === "text" ? "string" : text.result) :
    ["isEven", "isOdd", "not"].includes(name) ? "boolean" : "number";
  assert.deepEqual(args, { driveId: "driveId", driveItemId: "driveItemId", ...Object.fromEntries(inputs) });
  assert.deepEqual(JSON.parse(t.projection), { value: { nullable: result }, error: { nullable: "string" } });
}
