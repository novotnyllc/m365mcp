import assert from "node:assert/strict";
import type { Evidence, Source } from "./families.ts";
import { platformEvidence } from "./eligibility-platform.ts";
import { requestKey } from "./eligibility-restrictions.ts";
import { verifyRoutes } from "./eligibility-routes.ts";

type Owner = "team" | "chat" | "list" | "site";
const routes = new Map<string, string>();
const statuses = new Map<string, { topic: string; owner: Owner; type: string; reads: string[] }>();
for (const version of ["v1.0", "beta"]) {
  function add(topic: string, owner: Owner, path: string, canonical: string) {
    const type = topic === "Teams" ? "teamsAsyncOperation" : "richLongRunningOperation";
    const source = path.split("/").filter(p => p && !p.startsWith("{")).join(".");
    const reads = ["ListOperations", "GetOperations"].map(name => version + ":" + canonical + "." + name);
    for (const [verb, op] of [["POST", "Create"], ["PATCH", "Update"], ["DELETE", "Delete"]] as const) {
      const suffix = verb === "POST" ? "/operations" : "/operations/{" + type + "-id}";
      const id = version + ":" + source + "." + op + "Operations";
      assert(!statuses.has(id));
      routes.set(version + " " + verb + " " + path + suffix, id);
      statuses.set(id, { topic, owner, type, reads });
    }
  }
  for (const path of ["/teams/{team-id}", "/groups/{group-id}/team"]) add("Teams", "team", path, "teams");
  if (version === "beta") {
    for (const path of ["/chats/{chat-id}", "/me/chats/{chat-id}", "/users/{user-id}/chats/{chat-id}"]) {
      add("Teams", "chat", path, "chats");
    }
  } else {
    for (const path of ["/me/joinedTeams/{team-id}", "/users/{user-id}/joinedTeams/{team-id}"]) add("Teams", "team", path, "teams");
  }
  for (const path of ["/sites/{site-id}", "/groups/{group-id}/sites/{site-id}"]) {
    add("SharePoint", "site", path, "sites");
    add("SharePoint", "list", path + "/lists/{list-id}", "sites.lists");
  }
  for (const path of ["/drives/{drive-id}/list", "/shares/{sharedDriveItem-id}/list"]) add("Files", "list", path, "sites.lists");
}
verifyRoutes(routes, "0930be28be5a9221c808e7dab1e6565b4a6d89a89491ab1b23874fec03a10b25");

// Async operations describe work initiated elsewhere. Observe the Location
// returned by the service, preserving the initiating tasks and status reads.
export function statusMutation(row: Source, input: Evidence, documented: ReadonlySet<string>) {
  const rule = statuses.get(row.id);
  if (!rule || row.topic !== rule.topic || row.kind !== "operation" || row.scopes.length || row.documentation.length ||
      routes.get(row.version + " " + row.method + " " + row.path) !== row.id || !input.resourcePages || !input.models ||
      documented.has(requestKey(row.version, row.method + " " + row.path))) return;
  const model = input.models.get(row.id);
  const type = "microsoft.graph." + rule.type;
  const body = row.method === "DELETE" ? undefined : type;
  assert(model?.parent === "microsoft.graph." + rule.owner && model.request === body && model.response === body &&
    model.target === type + (row.method === "POST" ? "CollectionResponse" : ""), "review status mutation model " + row.id);
  const { resource, api, exclusion } = platformEvidence(input, row);
  const slug = rule.type.toLowerCase();
  const page = input.resourcePages.get(row.version + ":resources/" + slug + ".md");
  const table = page?.split(/^## Methods\s*$/m)[1]?.split(/^## /m)[0];
  const methods = table?.split("\n").map(line => line.trim()).filter(Boolean).slice(2)
    .map(line => /^\|\s*\[[^\]]+\]\(\.\.\/api\/([\w-]+)\.md\)/.exec(line)?.[1]);
  if (rule.topic === "Teams") {
    resource(slug, "When an async operation is initiated, the method returns a 202 Accepted response code.",
      "The response will also contain a Location header, which contains the location of the teamsAsyncOperation.",
      "Periodically check the status of the operation by making a GET request to this location");
    assert.deepEqual(methods, row.version === "beta" ? ["chat-list-operations", "teamsasyncoperation-get"] : undefined,
      "review Teams async operation methods");
    if (rule.owner === "chat") {
      resource("chat", "A collection of all the Teams async operations that ran or are running on the chat.");
      const scopes = ["Chat.Read", "Chat.ReadBasic", "Chat.ReadWrite"];
      api("chat-list-operations", "GET /chats/{}/operations", scopes);
      api("teamsasyncoperation-get", "GET /chats/{}/operations/{}", scopes);
    } else {
      resource("team", "The async operations that ran or are running on this team.", "[teamsAsyncOperation](teamsasyncoperation.md) | Create a team from scratch.");
      api("team-post", "POST /teams", ["Directory.ReadWrite.All", "Group.ReadWrite.All", "Team.Create"]);
    }
    return exclusion("Teams returns a status URL when it accepts a job. " + row.method + " would mutate the status record itself.");
  }

  resource(slug, "A value between 0 and 100 that indicates the progress of the operation.");
  const site = rule.owner === "site";
  resource(rule.owner, "richLongRunningOperation](../resources/richlongrunningoperation.md) collection",
    site ? (row.version === "beta" ? "long running operations for the site." : "long-running operations on the site.") :
      "long-running operations on the list.");
  const get = "richlongrunningoperation-get";
  assert.deepEqual(methods, row.version === "beta" ? ["site-list-operations", "list-list-operations", get] : [get],
    "review site and list status methods");
  const path = site ? "/sites/{}/operations" : "/sites/{}/lists/{}/operations";
  const scopes = ["Sites.FullControl.All", "Sites.Manage.All", "Sites.Read.All", "Sites.ReadWrite.All"];
  api(rule.owner + "-list-operations", "GET " + path, scopes);
  api(get, "GET " + path + "/{}", scopes);
  return exclusion("SharePoint publishes status retrieval for the " + rule.owner +
    " operation. The generated " + row.method + " targets its progress record directly.");
}

export function assertStatusReads(decisions: readonly {sourceId: string; kind: string; transportId?: string}[]) {
  const byId = new Map(decisions.map(row => [row.sourceId, row]));
  for (const [source, { reads }] of statuses) {
    if (byId.get(source)?.kind !== "excluded") continue;
    for (const id of reads) {
      const row = byId.get(id);
      assert(row && (row.kind === "pending" || (row.kind !== "excluded" && row.transportId)), "missing status read " + id);
    }
  }
}
