import assert from "node:assert/strict";
import test from "node:test";
import { assertEligibleCounterparts, eligibility } from "./eligibility.ts";
import { teamState } from "./eligibility-team-state.ts";
import { teamRecovery } from "./eligibility-team-recovery.ts";
import type { Source } from "./families.ts";

function source(method: string, path: string, operationId: string, version = "beta"): Extract<Source, { kind: "operation" }> {
  return { kind: "operation", topic: "Teams", method, path, operationId, version, id: version + ":" + operationId,
    subgroup: "fixture", grouped: [], documentation: [], scopes: [], selector: path.split("/")[1] ?? "",
    body: method === "POST" || method === "PATCH", unusual: false, parameters: [] };
}
const root = "/teamTemplateDefinition/{teamTemplateDefinition-id}/teamDefinition";
const definition = "beta:api/teamtemplatedefinition-get-teamdefinition.md";
const definitionRequest = "GET /teamwork/teamTemplates/{}/definitions/{}/teamDefinition";
const resources = new Map([
  ["beta:resources/teamtemplatedefinition.md", "Generic representation of a team template definition. " +
    "Encoded64 of `templateId` + `audience` + `locale`. |teamDefinition|[team](../resources/team.md)|"],
  ["beta:resources/teamstemplate.md", "even content that should be provisioned in a new team created using the template"],
  ["beta:resources/team.md", "Every team is associated with a [Microsoft 365 group]. The group has the same ID as the team"],
]);
const none = new Set<string>();

test("a schedule assignment requires a user and a scheduling group, distinct from the schedule definition", () => {
  const row = source("POST", root + "/schedule/shifts", "teamTemplateDefinition.teamDefinition.schedule.CreateShifts");
  const shifts = "beta:api/schedule-list-shifts.md";
  const type = "microsoft.graph.shift";
  const input = {
    sources: [row], resourcePages: new Map(resources)
      .set("beta:resources/schedule.md", "The shifts in the schedule.")
      .set("beta:resources/shift.md", "ID of the user assigned to the **shift**. Required. ID of the scheduling group the **shift** is part of. Required."),
    pageScopes: new Map([[definition, ["TeamTemplates.Read"]], [shifts,
      ["Group.Read.All", "Group.ReadWrite.All", "Schedule.Read.All", "Schedule.ReadWrite.All"]]]),
    apiRequests: new Map([[definition, new Set([definitionRequest])], [shifts, new Set(["GET /teams/{}/schedule/shifts"])]]),
    models: new Map([[row.id, { parent: "microsoft.graph.schedule", target: type + "CollectionResponse", request: type, response: type }]]),
  };
  const result = eligibility(input)[0];
  assert.equal(result?.kind, "excluded");
  assert.match(result.reason, /assigned to a user/);
  const tasks = ["teamwork.teamTemplates.definitions.GetTeamDefinition", "teams.team.CreateTeam", "teams.schedule.ListShifts"]
    .map(id => ({ sourceId: "beta:" + id, kind: "pending" }));
  assertEligibleCounterparts([result, ...tasks]);
  for (const task of tasks) {
    assert.throws(() => assertEligibleCounterparts([result, ...tasks.filter(entry => entry !== task)]), /missing user task/);
  }
  assert.throws(() => eligibility({ ...input, resourcePages: resources }), /resource evidence/);
  assert.throws(() => eligibility({ ...input, models: new Map([[row.id, { parent: "microsoft.graph.schedule",
    target: type + "CollectionResponse", request: "microsoft.graph.schedule", response: type }]]) }), /write schema/);
  const apiRequests = new Map(input.apiRequests).set("beta:api/new.md", new Set(["POST /teamTemplateDefinition/{}/teamDefinition/schedule/shifts"]));
  assert.throws(() => eligibility({ ...input, apiRequests }), /template state references/);
  for (const other of [
    source("GET", root + "/schedule", "teamTemplateDefinition.teamDefinition.GetSchedule"),
    source("GET", root + "/schedule/timeOffReasons", "teamTemplateDefinition.teamDefinition.schedule.ListTimeOffReasons"),
    source("POST", "/teams/{team-id}/schedule/shifts", "teams.schedule.CreateShifts"),
  ]) assert.equal(teamState(other, input, none), undefined);
});

test("a template action requires the exact API link, version, selector and documented live operation", () => {
  const row = source("POST", root + "/clone", "teamTemplateDefinition.teamTemplateDefinition.teamDefinition.clone");
  const clone = "beta:api/team-clone.md";
  const input = {
    sources: [row], resourcePages: resources, models: new Map([[row.id, { parent: "microsoft.graph.team" }]]),
    operationEvidence: new Map([[row.id, { url: "https://learn.microsoft.com/graph/api/team-clone?view=graph-rest-beta" }]]),
    apiRequests: new Map([[definition, new Set([definitionRequest])], [clone, new Set(["POST /teams/{}/clone"])]]),
    pageScopes: new Map([[definition, ["TeamTemplates.Read"]], [clone, ["Directory.ReadWrite.All", "Group.ReadWrite.All", "Team.Create"]]]),
  };
  assert.equal(eligibility(input)[0]?.kind, "excluded");
  assert.throws(() => eligibility({ ...input, operationEvidence: new Map() }), /template state references/);
  assert.throws(() => eligibility({ ...input, sources: [{ ...row, path: "/teams/{team-id}/clone" }] }), /template state route/);
  assert.throws(() => eligibility({ ...input, pageScopes: new Map() }), /permission evidence/);
  for (const [path, id] of [["/channels", "ListChannels"], ["/members", "ListMembers"], ["/channels/{channel-id}/tabs", "channels.ListTabs"],
    ["/channels/{channel-id}/messages", "channels.ListMessages"]] as const) {
    assert.equal(teamState(source("GET", root + path, "teamTemplateDefinition.teamDefinition." + id), input, none), undefined);
  }
});

test("allMembers count is tied to inherited membership of an actual shared channel", () => {
  const row = source("GET", root + "/channels/{channel-id}/allMembers/$count", "teamTemplateDefinition.teamDefinition.channels.allMembers.GetCount-8b96");
  const page = "beta:api/channel-list-allmembers.md";
  const input = {
    sources: [row], models: new Map([[row.id, { parent: "microsoft.graph.conversationMemberCollectionResponse" }]]),
    resourcePages: new Map(resources).set("beta:resources/channel.md", "It includes both direct and indirect members of shared channels."),
    pageScopes: new Map([[definition, ["TeamTemplates.Read"]], [page, ["ChannelMember.Read.All", "ChannelMember.ReadWrite.All"]]]),
    apiRequests: new Map([[definition, new Set([definitionRequest])], [page, new Set(["GET /teams/{}/channels/{}/allMembers"])]]),
  };
  assert.equal(eligibility(input)[0]?.kind, "excluded");
  assert.throws(() => eligibility({ ...input, resourcePages: resources }), /resource evidence/);
  assert.throws(() => eligibility({ ...input, models: new Map() }), /template state model/);
  assert.throws(() => eligibility({ ...input, sources: [{ ...row, path: row.path.replace("allMembers", "members") }] }), /template state route/);
});

test("a deleted chat inventory count requires an ID-only record and the deletion management lifecycle", () => {
  const row = source("GET", "/teamwork/deletedChats/$count", "teamwork.deletedChats.GetCount-fc09");
  const page = "beta:resources/deletedchat.md";
  const fields = "Represents a [chat](../resources/chat.md) that was deleted in Microsoft Teams.\n" +
    "## Methods\n|Method|Description|\n|[Get](../api/deletedchat-get.md)|Read|\n|[Restore](../api/deletedchat-undodelete.md)|Restore|\n" +
    "## Properties\n|Property|Type|Description|\n|:---|:---|:---|\n|id|String|The ID of a deleted chat. Inherited from [entity](../resources/entity.md).|\n";
  const apiRequests = new Map([
    ["beta:api/deletedchat-get.md", new Set(["GET /teamwork/deletedChats/{}"])],
    ["beta:api/deletedchat-undodelete.md", new Set(["POST /teamwork/deletedChats/{}/undoDelete"])],
    ["beta:api/chat-delete.md", new Set(["DELETE /chats/{}"])],
  ]);
  const input = {
    sources: [row], apiRequests, models: new Map([[row.id, { parent: "microsoft.graph.deletedChatCollectionResponse" }]]),
    resourcePages: new Map([
      [page, fields + "## Relationships\nNone."],
      ["beta:resources/teamwork.md", "|deletedChats|[deletedChat](../resources/deletedchat.md) collection|"],
      ["beta:resources/entity.md", "The unique identifier for an entity. Read-only."],
    ]),
    pageScopes: new Map(Array.from(apiRequests.keys(), name => [name, ["Chat.ManageDeletion.All"]])),
  };
  assert.equal(eligibility(input)[0]?.kind, "excluded");
  const resourcePages = new Map(input.resourcePages).set(page, fields + "|subject|String|Title|\n## Relationships\nNone.");
  assert.throws(() => eligibility({ ...input, resourcePages }), /deleted record fields/);
  assert.throws(() => eligibility({ ...input, pageScopes: new Map() }), /permission evidence/);
  const shared = source("GET", "/teamwork/deletedTeams/{deletedTeam-id}/channels", "teamwork.deletedTeams.ListChannels");
  assert.equal(teamRecovery(shared, input, none), undefined);
});

test("a named export requires matching typed binding, method reference and work-account denial", () => {
  const row = source("GET", "/me/chats/getAllMessages()", "me.chats.getAllMessages", "v1.0");
  const page = "v1.0:api/chats-getallmessages.md";
  const input = {
    sources: [row], models: new Map([[row.id, { parent: "microsoft.graph.chatCollectionResponse" }]]),
    resourcePages: new Map([["v1.0:resources/chat.md", "(../api/chats-getallmessages.md)"]]),
    operationEvidence: new Map([[row.id, { url: "https://learn.microsoft.com/graph/api/chats-getallmessages?view=graph-rest-1.0" }]]),
    pageScopes: new Map([[page, []]]), unsupported: new Set([page]),
    apiRequests: new Map([[page, new Set(["GET /users/{}/chats/getAllMessages"])]]),
  };
  const result = eligibility(input)[0];
  assert.equal(result?.kind, "excluded");
  assert.throws(() => assertEligibleCounterparts([result]), /missing user task/);
  assertEligibleCounterparts([result, { sourceId: "v1.0:chats.ListMessages", kind: "selected", transportId: "chat-read" }]);
  assert.throws(() => eligibility({ ...input, unsupported: new Set() }), /denial/);
  assert.throws(() => eligibility({ ...input, operationEvidence: new Map() }), /Teams operation link/);
  assert.throws(() => eligibility({ ...input, resourcePages: new Map() }), /resource evidence/);
  const unlinked = source("GET", "/chats/allMessages()", "chats.allMessages");
  assert.equal(teamRecovery(unlinked, input, none), undefined);
});
