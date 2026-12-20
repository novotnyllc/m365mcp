import assert from "node:assert/strict";
import test from "node:test";
import { assertEligibleCounterparts, eligibility } from "./eligibility.ts";
import type { Source } from "./families.ts";

const status = "v1.0:resources/richlongrunningoperation.md";
const get = "v1.0:api/richlongrunningoperation-get.md";
const list = "v1.0:api/list-list-operations.md";
const scopes = ["Sites.FullControl.All", "Sites.Manage.All", "Sites.Read.All", "Sites.ReadWrite.All"];
const type = "microsoft.graph.richLongRunningOperation";
const path = "/drives/{drive-id}/list/operations";
const row: Extract<Source, {kind: "operation"}> = {
  id: "v1.0:drives.list.CreateOperations", version: "v1.0", operationId: "drives.list.CreateOperations",
  topic: "Files", subgroup: "operations", kind: "operation", path, method: "POST", selector: "drives", unusual: false,
  body: true, grouped: [], documentation: [], parameters: [], scopes: [],
};

test("list operation metadata cannot be created directly, while actual operations and their status reads remain", () => {
  const page = "A value between 0 and 100 that indicates the progress of the operation.\n" +
    "## Methods\n|Method|Return|Description|\n|:--|:--|:--|\n|[Get](../api/richlongrunningoperation-get.md)|Record|Status|";
  const input = {
    sources: [row],
    models: new Map([[row.id, { parent: "microsoft.graph.list", request: type, response: type, target: type + "CollectionResponse" }]]),
    resourcePages: new Map([[status, page],
      ["v1.0:resources/list.md", "[richLongRunningOperation](../resources/richlongrunningoperation.md) collection of long-running operations on the list."]]),
    apiRequests: new Map([[get, new Set(["GET /sites/{}/lists/{}/operations/{}"])], [list, new Set(["GET /sites/{}/lists/{}/operations"])]]),
    pageScopes: new Map([[get, scopes], [list, scopes]]),
  };
  assert.equal(eligibility(input)[0]?.kind, "excluded");
  assert.throws(() => eligibility({ ...input, models: new Map() }), /status mutation model/);
  assert.throws(() => eligibility({ ...input, pageScopes: new Map() }), /permission evidence/);
  for (const changed of [{method: "GET"}, {path: "/drives/{drive-id}/list/items"}, {path: path + "/cancel"},
    {documentation: ["new"]}, {scopes: ["Sites.ReadWrite.All"]}]) {
    assert.equal(eligibility({ ...input, sources: [{ ...row, ...changed }] })[0]?.kind, "pending");
  }
  input.resourcePages.set(status, page + "\n|[Post](../api/richlongrunningoperation-post.md)|Record|Create|");
  assert.throws(() => eligibility(input), /status methods/);
});

test("Teams verifies the job initiation response, Location and status model together", () => {
  const team = { ...row, id: "v1.0:teams.DeleteOperations", operationId: "teams.DeleteOperations", topic: "Teams", method: "DELETE",
    path: "/teams/{team-id}/operations/{teamsAsyncOperation-id}", body: false };
  const create = "v1.0:api/team-post.md";
  const input = {
    sources: [team],
    models: new Map([[team.id, {parent: "microsoft.graph.team", target: "microsoft.graph.teamsAsyncOperation"}]]),
    resourcePages: new Map([
      ["v1.0:resources/team.md", "The async operations that ran or are running on this team. " +
        "[teamsAsyncOperation](teamsasyncoperation.md) | Create a team from scratch."],
      ["v1.0:resources/teamsasyncoperation.md", "When an async operation is initiated, the method returns a 202 Accepted response code. " +
        "The response will also contain a Location header, which contains the location of the teamsAsyncOperation. " +
        "Periodically check the status of the operation by making a GET request to this location"],
    ]),
    apiRequests: new Map([[create, new Set(["POST /teams"])]]),
    pageScopes: new Map([[create, ["Directory.ReadWrite.All", "Group.ReadWrite.All", "Team.Create"]]]),
  };
  assert.equal(eligibility(input)[0]?.kind, "excluded");
  input.apiRequests.set("v1.0:api/other.md", new Set(["DELETE /teams/{}/operations/{}"]));
  assert.equal(eligibility(input)[0]?.kind, "pending");
  input.apiRequests.delete("v1.0:api/other.md");
  input.resourcePages.delete("v1.0:resources/teamsasyncoperation.md");
  assert.throws(() => eligibility(input), /resource evidence/);
});

test("preserve the list and get status decisions on the target type and Graph version", () => {
  const change = { sourceId: row.id, kind: "excluded" };
  const read = { sourceId: "v1.0:sites.lists.GetOperations", kind: "pending" };
  const listing = { sourceId: "v1.0:sites.lists.ListOperations", kind: "selected", transportId: "list-operations" };
  assertEligibleCounterparts([change, read, listing]);
  assert.throws(() => assertEligibleCounterparts([change, read]), /missing status read/);
  assert.throws(() => assertEligibleCounterparts([change, listing, { ...read, kind: "excluded" }]), /missing status read/);
});
