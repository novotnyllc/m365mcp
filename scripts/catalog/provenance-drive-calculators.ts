import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import type { Evidence } from "./families.ts";
import { functionSchema } from "./provenance-functions.ts";

export const driveFunctions = "/drives/{drive-id}/items/{driveItem-id}/workbook/functions/";
export const driveAction = "drives.drive.items.driveItem.workbook.functions.";
export const lookupSample = "includes/snippets/csharp/v1/look-up-value-in-table-csharp-snippets.md";
const models = {
  "v1.0": "7f94057ea0cb22b7ae53b88ee798f5484bd7bccd2796fa2338e7899f30dbfc03",
  beta: "14351c34077a87514b26f286748bede812711875e53fb88dd0755a3079dcf82c",
};

function record(v: unknown): Record<string, unknown> {
  assert(v && typeof v === "object" && !Array.isArray(v), "missing workbook action schema");
  return v as Record<string, unknown>;
}

// Both pinned CSDL files use these literal EDM declarations. Check the full
// bound action, including argument order. graph.Json does not attest a scalar
// type, an account permission or a supported alternative selector.
export function verifyDriveAction(graph: string, name: string, item: Record<string, unknown>) {
  const post = record(item.post);
  assert.equal(post.operationId, driveAction + name);
  assert.equal(post["x-ms-docs-operation-type"], "action");
  assert(!post.deprecated && !post.parameters && !post["x-ms-pageable"]);
  assert(Array.isArray(item.parameters));
  assert.deepEqual(item.parameters.map(p => [p.name, p.in, p.required, p.schema.type, p["x-ms-docs-key-type"]]),
    [["drive-id", "path", true, "string", "drive"], ["driveItem-id", "path", true, "string", "driveItem"]]);
  const keys: string[] = [];
  if (post.requestBody !== undefined) {
    const body = record(post.requestBody);
    const schema = record(record(record(body.content)["application/json"]).schema);
    assert(body.required === true && schema.type === "object");
    keys.push(...Object.keys(record(schema.properties)));
    assert(keys.length);
    assert.deepEqual(schema.properties, Object.fromEntries(keys.map(k => [k, {}])));
  }
  const success = record(record(post.responses)["2XX"]);
  assert.deepEqual(record(record(success.content)["application/json"]).schema,
    { anyOf: [{ $ref: "#/components/schemas/microsoft.graph.workbookFunctionResult" }, { type: "object", nullable: true }] });
  const declaration = ['<Action Name="' + name + '" IsBound="true">',
    '<Parameter Name="bindparameter" Type="graph.workbookFunctions" />',
    ...keys.map(k => '<Parameter Name="' + k + '" Type="graph.Json" />'),
    '<ReturnType Type="graph.workbookFunctionResult" />', '</Action>'].join("\n");
  assert(graph.includes(declaration), "CSDL workbook action drift " + name);
  return functionSchema(driveAction + name, post);
}

export function verifyDriveModel(version: string, csdl: Buffer, paths: Record<string, unknown>) {
  assert(version === "v1.0" || version === "beta");
  assert.equal(createHash("sha256").update(csdl).digest("hex"), models[version], "review workbook model pin");
  const graph = csdl.toString().split('<Schema Namespace="microsoft.graph" Alias="graph"')[1]?.split("</Schema>")[0]
    ?.split("\n").map(line => line.trim()).join("\n");
  assert(graph && graph.includes('<EntitySet Name="drives" EntityType="microsoft.graph.drive" />'));
  for (const [parent, property, type] of [
    ["drive", "items", "Collection(graph.driveItem)"], ["driveItem", "workbook", "graph.workbook"],
    ["workbook", "functions", "graph.workbookFunctions"],
  ]) {
    const entity: string | undefined = graph.split('<EntityType Name="' + parent + '" ')[1]?.split("</EntityType>")[0];
    assert(entity?.includes('<NavigationProperty Name="' + property + '" Type="' + type + '" ContainsTarget="true" />'));
  }
  // Keep the exact action set independent of the schema pairing below.
  assert.equal(graph.split('<Parameter Name="bindparameter" Type="graph.workbookFunctions" />').length - 1, 366);
  assert(graph.includes('<EntityType Name="workbookFunctionResult" BaseType="graph.entity">\n' +
    '<Property Name="error" Type="Edm.String" />\n<Property Name="value" Type="graph.Json" />\n</EntityType>'));
  const entries = Object.entries(paths).filter(([path]) => path.startsWith(driveFunctions));
  assert.equal(entries.length, 366);
  const typed = entries.map(([path, item]) => verifyDriveAction(graph, path.slice(driveFunctions.length), record(item)));
  assert.equal(typed.filter(Boolean).length, 232);
}

// Scope derives from the Excel resource and delegated session permission,
// not from the example's arguments. VLOOKUP corroborates the drive location
// and session header only. No range-valued call enters this scalar set.
export function verifyDriveDocumentation(file: (name: string) => string, pages: Evidence["pageScopes"]) {
  const excel = file("excel.md");
  assert(excel.includes("Excel workbooks stored in OneDrive for Business") &&
    excel.includes("access a workbook through the [Drive API](drive.md) by identifying the location of the file in the URL") &&
    excel.includes("* Files.ReadWrite (for read and write actions)") &&
    excel.includes("When the value of `persistChanges` is set to `false`, a nonpersistent session id is returned."));
  assert(file("../api/driveitem-get.md").split("\n").includes("GET /drives/{drive-id}/items/{item-id}") &&
    file("driveitem.md").includes("For files that are Excel spreadsheets, access to the workbook API") &&
    file("workbook.md").includes("providing the function argument(s) in the body using a JSON object") &&
    file("../../../concepts/excel-use-functions.md").includes("invoke any workbook function"));
  for (const slug of ["driveitem-get", "workbook-createsession", "workbook-closesession"]) {
    assert(pages.get("v1.0:api/" + slug + ".md")?.includes("Files.ReadWrite"), "missing delegated scope " + slug);
  }
  const practice = file("../../../concepts/workbook-best-practice.md");
  assert(practice.includes("[!INCLUDE [sample-code](../" + lookupSample + ")]"));
  const sdk = file("../../../" + lookupSample);
  assert(sdk.includes('var result = await graphClient.Drives["{drive-id}"].Items["{driveItem-id}"].Workbook.Functions.Vlookup.PostAsync(requestBody, (requestConfiguration) =>') &&
    sdk.includes('requestConfiguration.Headers.Add("workbook-session-id", "{session-id}");'));
}
