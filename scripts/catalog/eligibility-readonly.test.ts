import assert from "node:assert/strict";
import test from "node:test";
import type { Evidence, Source } from "./families.ts";
import { assertReadOnlyNavigation } from "./eligibility-readonly.ts";

const expected = { parent: "plannerTask", property: "details", resource: "plannerTaskDetails",
  methods: ["plannertaskdetails-get", "plannertaskdetails-update"] };
const row: Extract<Source, { kind: "operation" }> = {
  version: "beta", id: "beta:remove", operationId: "remove", kind: "operation", topic: "Tasks", subgroup: "planner",
  path: "/groups/{group-id}/planner/plans/{plannerPlan-id}/tasks/{plannerTask-id}/details", method: "DELETE",
  body: false, grouped: [], parameters: [], scopes: [], documentation: [], selector: "groups", unusual: false,
};
const model = { parent: "microsoft.graph.plannerTask", target: "microsoft.graph.plannerTaskDetails" };
const owner = "## Relationships\n|details|[plannerTaskDetails](plannertaskdetails.md)| Read-only. Nullable.|";
const table = "## Methods\n| Method | Return type | Description |\n|:--|:--|:--|\n";
const page = table + expected.methods.map(slug => "|[Method](../api/" + slug + ".md)|Details|Details.|").join("\n");
const read = "beta:api/plannertaskdetails-get.md";
const update = "beta:api/plannertaskdetails-update.md";

function evidence(parent = owner, target = page) {
  return {
    sources: [row], models: new Map([[row.id, model]]), pageScopes: new Map(),
    resourcePages: new Map([["beta:resources/plannertask.md", parent], ["beta:resources/plannertaskdetails.md", target]]),
    apiRequests: new Map([[read, new Set(["GET /planner/tasks/{}/details"])], [update, new Set(["PATCH /planner/tasks/{}/details"])]]),
  } satisfies Evidence;
}

test("a read-only relationship requires matching parent and target models, methods and request evidence", () => {
  const input = evidence();
  assertReadOnlyNavigation(input, row, expected);
  for (const change of [{ method: "GET" }, { path: "/me/planner/tasks/{plannerTask-id}/other" },
    { documentation: ["update"] }, { scopes: ["Tasks.ReadWrite"] }, { body: true }]) {
    assert.throws(() => assertReadOnlyNavigation(input, { ...row, ...change }, expected));
  }
  for (const change of [{ target: "microsoft.graph.other" }, { parent: "microsoft.graph.other" }]) {
    assert.throws(() => assertReadOnlyNavigation({ ...input, models: new Map([[row.id, { ...model, ...change }]]) }, row, expected));
  }
  const operationEvidence = new Map([[row.id, { url: "https://learn.microsoft.com/graph/api/other" }]]);
  assert.throws(() => assertReadOnlyNavigation({ ...input, operationEvidence }, row, expected));
  for (const modified of [evidence(owner.replace("Read-only.", "Writable.")), evidence(owner.replace("plannerTaskDetails", "other")),
    evidence(owner.replace("details|", "other|")), evidence(owner, page + "\n|[Delete](../api/delete.md)|None|Delete.|"),
    evidence(owner, page + "\n|Unknown operation|None|Delete.|"), evidence(owner, table)]) {
    assert.throws(() => assertReadOnlyNavigation(modified, row, expected));
  }
  input.apiRequests.delete(read);
  assert.throws(() => assertReadOnlyNavigation(input, row, expected), /missing method/);
});

test("supported edits and contradictory templates block the generated deletion proof", () => {
  const input = evidence();
  const edit = { ...row, method: "PATCH", body: true };
  const models = new Map([[row.id, { ...model, request: model.target, response: model.target }]]);
  assert.throws(() => assertReadOnlyNavigation({ ...input, models }, edit, expected), /conflicting target method/);
  input.apiRequests.set("beta:api/another.md", new Set(["DELETE /planner/tasks/{}/details"]));
  assert.throws(() => assertReadOnlyNavigation(input, row, expected), /contrary request/);
});

test("a history collection needs a typed item, matching collection shape and a list-only method table", () => {
  const history = { parent: "plannerPlan", property: "historyItems", resource: "plannerHistoryItem",
    methods: ["plannerplan-list-historyitems"] };
  const create = { ...row, method: "POST", body: true, path: "/planner/plans/{plannerPlan-id}/historyItems" };
  const type = "microsoft.graph.plannerHistoryItem";
  const info = { parent: "microsoft.graph.plannerPlan", target: type + "CollectionResponse", request: type, response: type };
  const input = {
    sources: [create], models: new Map([[row.id, info]]), pageScopes: new Map(),
    resourcePages: new Map([
      ["beta:resources/plannerplan.md", "## Relationships\n|historyItems|[plannerHistoryItem](../resources/plannerhistoryitem.md) collection|Read-only.|"],
      ["beta:resources/plannerhistoryitem.md", table + "|[List](../api/plannerplan-list-historyitems.md)|History|List.|"],
    ]),
    apiRequests: new Map([["beta:api/plannerplan-list-historyitems.md", new Set(["GET /planner/plans/{}/historyItems"])]]),
  };
  assertReadOnlyNavigation(input, create, history);
  for (const change of [{ target: type }, { request: "microsoft.graph.other" }, { response: "microsoft.graph.other" }]) {
    input.models.set(row.id, { ...info, ...change });
    assert.throws(() => assertReadOnlyNavigation(input, create, history), /target model/);
  }
});
