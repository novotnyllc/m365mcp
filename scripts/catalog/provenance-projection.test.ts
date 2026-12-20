import assert from "node:assert/strict";
import test from "node:test";
import { projectionIndex } from "./provenance-projection.ts";
import type { Transport } from "./resolution.ts";

const read: Transport = {
  method: "GET", version: "v1.0", operationId: "items", path: "/me/items", scope: "Items.Read", documentation: "item-list",
  target: "me", effect: "read", authority: "items.list", id: "items.list", projection: '{"id":"id","name":"string"}',
  paging: "page", preconditions: '{"matchArgs":{"parent.id":"id"}}',
};
const ref = (name: string) => ({ $ref: "#/components/schemas/" + name });
const operation = { responses: { "2XX": { $ref: "#/components/responses/list" } }, "x-ms-pageable": { nextLinkName: "@odata.nextLink" } };
const components = {
  responses: { list: { content: { "application/json": { schema: ref("collection") } } } },
  schemas: {
    collection: { properties: { value: { type: "array", items: ref("item") } } },
    entity: { properties: { id: { type: "string" } } },
    item: { allOf: [ref("entity"), { properties: { name: { type: "string" }, parent: ref("entity") } }] },
  },
};

test("direct declaration review includes inherited properties, guard fields and paging, preserving unknown references", () => {
  const index = projectionIndex([read]);
  index.capture("a", read.path, operation, components);
  index.capture("b", read.path, { responses: operation.responses }, { ...components,
    schemas: { ...components.schemas, entity: { properties: { id: { type: "number" } } } } });
  assert.deepEqual(index.compare("a", "b", read.id), {
    fields: ["id", "name", "parent", "@paging"], changed: ["id"], missing: ["@paging"], referenced: ["parent"],
  });
  index.capture("c", read.path, operation, { ...components, schemas: { ...components.schemas, item: ref("item") } });
  assert.deepEqual(index.compare("a", "c", read.id)?.missing, ["id", "name", "parent"]);
  assert.equal(index.compare("a", "b", "other"), undefined);
});

test("derived and binary results cannot establish projected JSON parity", () => {
  for (const preconditions of ['{"binary":"textRange"}', '{"taskData":"delta"}']) {
    const index = projectionIndex([{ ...read, preconditions }]);
    for (const key of ["a", "b"]) index.capture(key, read.path, operation, components);
    assert.equal(index.compare("a", "b", read.id), undefined);
  }
});
