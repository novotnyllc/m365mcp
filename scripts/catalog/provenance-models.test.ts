import assert from "node:assert/strict";
import test from "node:test";
import { modelIndex } from "./provenance-models.ts";

test("navigation evidence uses exact JSON declarations and corresponding parent GET, never nearby selectors", () => {
  const ref = (name: string) => ({ $ref: "#/components/schemas/" + name });
  const body = (name: string) => ({ content: { "application/json": { schema: ref(name) } } });
  const get = (name: string) => ({ responses: { "2XX": body(name) } });
  const path = "/plans/{id}/historyItems";
  const item = path + "/{item-id}";
  const list = { responses: { "2XX": { $ref: "#/components/responses/list" } } };
  const index = modelIndex({ "/plans/{id}": { get: get("plan") }, [path]: { get: list }, [item]: { get: get("item") } },
    { schemas: { plan: {}, item: {}, items: { allOf: [{ properties: { value: { type: "array", items: ref("item") } } }] } },
      responses: { list: body("items") } });
  assert.equal(index(path, list).collection, "item");
  assert.equal(index(path, { requestBody: body("item") }).request, "item");
  assert.equal(index(item, {}).target, "item");
  assert.equal(index(item, {}).parent, "plan");
  assert.equal(index(item.replace("{id}", "{other}"), {}).parent, undefined);
  assert.equal(index(path, get("undeclared")).response, undefined);
});

test("an explicitly typed format or sort property can corroborate a nullable range without resolving the union", () => {
  const type = "microsoft.graph.workbookRange";
  const ref = { $ref: "#/components/schemas/" + type };
  const empty = { type: "object", nullable: true };
  const parent = "/drives/{id}/items/{item}/workbook/names/{name}/range()";
  function model(key: string, declaration: string, pair: unknown[]) {
    const path = parent + "/" + key;
    const get = { responses: { "2XX": { content: { "application/json": { schema: { anyOf: pair } } } } } };
    return modelIndex({ [parent]: { get }, [path]: {
      description: "Provides operations to manage the " + declaration + " property of the " + type + " entity.",
    } }, { schemas: { [type]: {} } })(path, {});
  }
  for (const key of ["format", "sort"]) {
    const row = model(key, key, [ref, empty]);
    assert.equal(row.propertyOwner, type);
    assert.equal(row.parent, undefined);
    for (const pair of [[empty, ref], [ref], [ref, empty, empty], [ref, { ...empty, title: "other" }]]) {
      assert.equal(model(key, key, pair).propertyOwner, undefined);
    }
  }
  assert.equal(model("format", "sort", [ref, empty]).propertyOwner, undefined);
  assert.equal(model("values", "values", [ref, empty]).propertyOwner, undefined);
});
