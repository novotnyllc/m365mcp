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
