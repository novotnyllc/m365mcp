import assert from "node:assert/strict";
import test from "node:test";
import { assertEligibleCounterparts, eligibility } from "./eligibility.ts";
import type { Source } from "./families.ts";

function operation(topic: string, operationId: string, path: string, method: string): Extract<Source, { kind: "operation" }> {
  return {
    id: "beta:" + operationId, version: "beta", operationId, topic, subgroup: "test", kind: "operation",
    path, method, selector: "id", unusual: false, body: method !== "DELETE", grouped: [], documentation: [], parameters: [], scopes: [],
  };
}

function fixture(row: ReturnType<typeof operation>, parent: string, target: string) {
  const type = "microsoft.graph." + target;
  const body = row.body ? type : undefined;
  const input = {
    sources: [row], resourcePages: new Map<string, string>(), apiRequests: new Map<string, Set<string>>(),
    pageScopes: new Map<string, string[]>(),
    models: new Map([[row.id, { parent: "microsoft.graph." + parent, request: body, response: body,
      target: type + (row.method === "POST" ? "CollectionResponse" : "") }]]),
  };
  function api(name: string, request: string, scopes: string[]) {
    const key = "beta:api/" + name + ".md";
    input.apiRequests.set(key, new Set([request]));
    input.pageScopes.set(key, scopes);
  }
  return { input, api };
}

const task = operation("Tasks", "planner.plans.DeleteTasks", "/planner/plans/{plannerPlan-id}/tasks/{plannerTask-id}", "DELETE");
test("read-only Planner membership needs an exact owner, target, list, canonical mutation and no conflicting request", () => {
  const { input, api } = fixture(task, "plannerPlan", "plannerTask");
  const owner = "beta:resources/plannerplan.md";
  const relationship = "|tasks|[plannerTask](../resources/plannertask.md) collection| Read-only. Nullable.|\n" +
    "[List plan tasks](../api/plannerplan-list-tasks.md)";
  input.resourcePages.set(owner, relationship);
  input.resourcePages.set("beta:resources/plannertask.md", "[Delete](../api/plannertask-delete.md)");
  api("plannerplan-list-tasks", "GET /planner/plans/{}/tasks", ["Group.Read.All", "Group.ReadWrite.All", "Tasks.Read", "Tasks.ReadWrite"]);
  api("plannertask-delete", "DELETE /planner/tasks/{}", ["Group.ReadWrite.All", "Tasks.ReadWrite"]);
  const [result] = eligibility(input);
  assert.equal(result?.kind, "excluded");
  assert(result?.evidence?.includes("beta:api/plannertask-delete.md"));
  for (const changed of [{ method: "PATCH" }, { path: "/planner/tasks/{plannerTask-id}" }, { topic: "Teams" },
    { operationId: "other", id: "beta:other" }, { documentation: ["other"] }, { scopes: ["Tasks.ReadWrite"] }]) {
    assert.equal(eligibility({ ...input, sources: [{ ...task, ...changed }] })[0]?.kind, "pending");
  }
  assert.throws(() => eligibility({ ...input, sources: [{ ...task, version: "v1.0" }] }), /version or identity/);
  assert.throws(() => eligibility({ ...input, models: new Map() }), /projection model/);
  assert.throws(() => eligibility({ ...input, pageScopes: new Map() }), /permission evidence/);
  input.resourcePages.set(owner, relationship.replace("Read-only.", "Editable."));
  assert.throws(() => eligibility(input), /Planner relationship/);
  input.resourcePages.set(owner, relationship);
  api("new", "DELETE /planner/plans/{}/tasks/{}", ["Tasks.ReadWrite"]);
  assert.equal(eligibility(input)[0]?.kind, "pending");
});

function properties(names: string[]) {
  return "\n## Properties\n|Property|Description|\n|---|---|\n" + names.map(name => "| " + name + " | Read-only. |").join("\n");
}

test("activity reports require read-only intervals and an unchanged activity method table", () => {
  const row = operation("Files", "drives.items.analytics.CreateItemActivityStats",
    "/drives/{drive-id}/items/{driveItem-id}/analytics/itemActivityStats", "POST");
  const { input, api } = fixture(row, "itemAnalytics", "itemActivityStat");
  input.resourcePages.set("beta:resources/itemanalytics.md", "provides analytics about activities that took place on an item. " +
    "Analytics over the item's lifespan. Analytics for the last seven days. [getActivitiesByInterval]: ../api/itemactivity-getbyinterval.md");
  const stat = "beta:resources/itemactivitystat.md";
  const stats = "Exposes the **itemActivities** represented in this **itemActivityStat** resource." +
    properties(["access", "create", "edit", "delete", "move", "startDateTime", "endDateTime", "incompleteData", "isTrending"]);
  input.resourcePages.set(stat, stats);
  const activity = "beta:resources/itemactivity.md";
  const methods = "Identity of who performed the action. Read-only. The unique identifier of the activity. Read-only.\n" +
    "## Methods\n|Method|Type|\n|---|---|\n| [List activities](../api/itemactivity-list.md) | List |";
  input.resourcePages.set(activity, methods);
  const scopes = ["Files.Read", "Files.Read.All", "Files.ReadWrite", "Files.ReadWrite.All", "Sites.Read.All", "Sites.ReadWrite.All"];
  api("itemanalytics-get", "GET /drives/{}/items/{}/analytics", scopes);
  api("itemactivity-getbyinterval", "GET /drives/{}/items/{}/getActivitiesByInterval(startDateTime={},endDateTime={},interval={})", scopes);
  assert.equal(eligibility(input)[0]?.kind, "excluded");
  input.resourcePages.set(stat, stats.replace("Read-only.", "Writable."));
  assert.throws(() => eligibility(input), /output mutability/);
  input.resourcePages.set(stat, stats);
  input.resourcePages.set(activity, methods + "\n| [Post](../api/create.md) | Activity |");
  assert.throws(() => eligibility(input), /activity methods/);
});

test("snapshot writes retain current fields, restore and the separate version deletion question", () => {
  const path = "/sites/{site-id}/lists/{list-id}/items/{listItem-id}/versions/{listItemVersion-id}";
  const row = operation("SharePoint", "sites.lists.items.versions.UpdateFields", path + "/fields", "PATCH");
  const { input, api } = fixture(row, "listItemVersion", "fieldValueSet");
  const page = "beta:resources/listitemversion.md";
  const version = "The following tasks are available for listItemVersion resources. [version-restore]: ../api/listitemversion-restore.md\n" +
    "A collection of the fields and values for this version of the list item.\n" +
    "## Tasks on ListItemVersion resources\n|Task|Method|\n|---|---|\n| [List versions][version-list] | GET |\n" +
    "| [Get version][version-get] | GET |\n| [Restore version][version-restore] | POST |" +
    properties(["id", "lastModifiedBy", "lastModifiedDateTime", "published"]);
  input.resourcePages.set(page, version);
  const base = "/sites/{}/lists/{}/items/{}/";
  api("listitem-list-versions", "GET " + base + "versions", ["Sites.Read.All", "Sites.ReadWrite.All"]);
  api("listitemversion-get", "GET " + base + "versions/{}", ["Sites.Read.All", "Sites.ReadWrite.All"]);
  api("listitemversion-restore", "POST " + base + "versions/{}/restoreVersion", ["Sites.FullControl.All", "Sites.Manage.All", "Sites.ReadWrite.All"]);
  api("listitem-update", "PATCH " + base + "fields", ["Sites.ReadWrite.All"]);
  const extra = operation("SharePoint", "sites.lists.items.DeleteVersions", path, "DELETE");
  assert.deepEqual(eligibility({ ...input, sources: [row, extra] }).map(r => r.kind), ["excluded", "pending"]);
  input.resourcePages.set(page, version.replace("[Get version]", "[Update version]"));
  assert.throws(() => eligibility(input), /historical version tasks/);
});

test("final ledger preserves both the list and the direct Planner operation of the same version", () => {
  const generated = { sourceId: task.id, kind: "excluded" };
  const list = { sourceId: "beta:planner.plans.ListTasks", kind: "selected", transportId: "list" };
  const direct = { sourceId: "beta:planner.DeleteTasks", kind: "pending" };
  assertEligibleCounterparts([generated, list, direct]);
  assert.throws(() => assertEligibleCounterparts([generated, list, { ...direct, kind: "excluded" }]), /missing projection counterpart/);
  assert.throws(() => assertEligibleCounterparts([generated, list, { ...direct, sourceId: "v1.0:planner.DeleteTasks" }]), /missing projection counterpart/);
  assert.throws(() => assertEligibleCounterparts([generated, direct]), /missing projection counterpart/);
});
