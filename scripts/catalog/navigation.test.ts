import assert from "node:assert/strict";
import test from "node:test";
import { compareNavigation, contractDifferences, counterpartEvidence, groupSetWitness, navigationEdge, rangeMember } from "./navigation.ts";
import type { Transport } from "./resolution.ts";

const workbook = "/drives/{drive-id}/items/{driveItem-id}/workbook";
const site = "/sites/{site-id}/termStore";
const nested = workbook + "/worksheets/{workbookWorksheet-id}/tables/{workbookTable-id}";
const table = workbook + "/tables/{workbookTable-id}";
const set = site + "/sets/{set-id}";
const key = (type: string, suffix = "") => ({ name: type + "-id" + suffix, required: true, in: "path",
  "x-ms-docs-key-type": type, schema: { type: "string" } });

test("retain parent obligations and preserve all location and terminal selectors", () => {
  const tail = "/columns/{workbookTableColumn-id}/range()/columnsBefore(count={count})";
  assert.equal(navigationEdge("beta", nested + tail)?.path, table + tail);
  assert.equal(navigationEdge("v1.0", site + "/groups/{group-id}/sets/{set-id}/relations/{relation-id}/toTerm")?.path,
    set + "/relations/{relation-id}/toTerm");
  const via = "/groups/{group-id}/sites/{site-id}/termStores/{store-id}";
  const source = via + "/groups/{group-id1}/sets/{set-id}";
  assert.equal(navigationEdge("v1.0", source)?.path, via + "/sets/{set-id}");
  assert.equal(navigationEdge("beta", source), undefined);
  assert.equal(navigationEdge("v1.0", source.replace("{group-id1}", "{group-id}")), undefined);
  for (const path of [table, nested.replace("/tables/{workbookTable-id}", "/tables"),
    nested.replace("{workbookTable-id}", "itemAt(index={index})"), nested.replace("/tables/", "/names/"),
    nested.replace("/tables/", "/Tables/"), nested.replace("/drives/{drive-id}", "/me/drive"),
    set + "/parentGroup/sets", set + "/children", set + "/terms", set + "/relations/{relation-id}/fromTerm"]) {
    assert.equal(navigationEdge("v1.0", path), undefined);
  }
});

test("secondary set and term bindings retain the second ID instead of the parent's ID", () => {
  const source = set + "/parentGroup/sets/{set-id1}";
  const get = { operationId: "get", responses: { "2XX": { schema: "set" } } };
  const indexed = { get, parameters: [key("site"), key("set"), key("set", "1")] };
  const paths = { [source]: indexed, [set]: { get, parameters: [key("site"), key("set")] } };
  const result = compareNavigation("beta", source, paths);
  assert.deepEqual(result?.rename, ["set-id1", "set-id"]);
  assert.deepEqual(result?.differences, []);
  assert.throws(() => compareNavigation("beta", source, { ...paths,
    [source]: { get, parameters: [key("site"), key("set")] } }), /nested key/);
  const term = set + "/terms/{term-id}";
  const child = navigationEdge("beta", term + "/children/{term-id1}/relations");
  assert.deepEqual(child?.rename, ["term-id1", "term-id"]);
  assert.equal(child?.path, term + "/relations");
  assert.equal(navigationEdge("v1.0", set + "/children/{term-id}")?.via, "setChild");
});

test("a matching output alone cannot conceal field, paging, authority or method changes", () => {
  const get = { operationId: "read", responses: { "2XX": { schema: "table" } } };
  const parent = { get, parameters: [key("workbookWorksheet"), key("workbookTable")] };
  const paths = { [nested]: parent, [table]: { get: { ...get, security: ["different"], parameters: [{ name: "$select" }],
    "x-ms-pageable": { nextLinkName: "next" } }, parameters: [key("workbookTable")] } };
  assert.deepEqual(compareNavigation("beta", nested, paths)?.differences, ["fieldsAndQuery", "paging", "security"]);
  assert.throws(() => compareNavigation("beta", nested, { ...paths,
    [nested]: { ...parent, get: { ...get, requestBody: {} } } }), /body-free/);
  const t: Transport = { id: "read", authority: "read", effect: "read", version: "v1.0", method: "GET",
    path: table, operationId: "read", documentation: "table-get", scope: "Files.ReadWrite", target: "drives",
    paging: "single", projection: "{}", preconditions: "{}" };
  assert.equal(counterpartEvidence("read", t, table, "beta").sameVersion, false);
  assert.throws(() => counterpartEvidence("read", t, nested, "v1.0"));
  assert.deepEqual(contractDifferences(t, { ...t, projection: '{"name":"string"}', authority: "alternate",
    paging: "page", preconditions: '{"consumes":{"itemId":{"from":["other"]}}}' }),
  ["authority", "projection", "paging", "preconditions", "producer"]);
});

test("range functions preserve the receiver, typed overload and distinct cell coordinates", () => {
  const receiver = workbook + "/worksheets/{workbookWorksheet-id}/cell(row={row},column={column})";
  const path = receiver + "/row(row={row1})";
  const get = { operationId: "row", responses: { "2XX": { content: { "application/json": {
    schema: { anyOf: [{ $ref: "#/components/schemas/microsoft.graph.workbookRange" }, { type: "object", nullable: true }] },
  } } } } };
  const slot = { name: "row1", in: "path", required: true, schema: { type: "number", format: "int32" } };
  const paths = { [receiver]: { get }, [path]: { get, parameters: [slot] } };
  assert.deepEqual(rangeMember(path, paths), { receiver, member: "row(row={row})",
    slots: [{ name: "row", slot: "row1", type: "Int32" }], result: "workbookRange" });
  assert.equal(rangeMember(path, { [path]: paths[path]! }), undefined);
  assert.throws(() => rangeMember(path, { ...paths, [path]: { get, parameters: [{ ...slot, name: "row" }] } }));
  assert.throws(() => rangeMember(path, { ...paths, [path]: { get, parameters: [{ ...slot, schema: { type: "string" } }] } }));
});

test("the signed set reader verifies the original site and group without proving the nested operation", async () => {
  const { evidenceReads } = await import("../../packages/graph/src/registry.ts");
  const t = evidenceReads.find(r => r.transport.id === "sharepoint.taxonomy.set")!.transport;
  const id = "v1.0:sites.termStore.groups.GetSets";
  assert.equal(groupSetWitness(id, t)?.verifies, "parentGroup.id");
  assert.equal(groupSetWitness("beta:sites.termStore.groups.GetSets", t), undefined);
  assert.equal(groupSetWitness("v1.0:sites.termStore.sets.parentGroup.GetSets", t), undefined);
  for (const patch of [{ termSet: false }, { matchArgs: {} }, { consumes: {} }]) {
    assert.throws(() => groupSetWitness(id, { ...t, preconditions: JSON.stringify({ ...JSON.parse(t.preconditions), ...patch }) }));
  }
  assert.throws(() => groupSetWitness(id, { ...t, scope: "Sites.Read.All" }));
});
