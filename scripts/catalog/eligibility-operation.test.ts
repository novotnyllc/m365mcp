import assert from "node:assert/strict";
import test from "node:test";
import { eligibility, assertEligibleCounterparts } from "./eligibility.ts";
import { assertOperationDescriptions, operationConflict } from "./eligibility-operation.ts";
import type { Source } from "./families.ts";

function source(topic: string, method: string, path: string, operationId: string): Extract<Source, { kind: "operation" }> {
  return { kind: "operation", topic, method, path, operationId, version: "beta", id: "beta:" + operationId,
    subgroup: "fixture", grouped: [], documentation: [], scopes: [], selector: path.split("/")[1] ?? "",
    body: method === "POST", unusual: false, parameters: [] };
}

function binding(row: Source, parent: string, resource: string, slug: string, request: string, text = "(../api/" + slug + ".md)") {
  const key = "beta:api/" + slug + ".md";
  return {
    sources: [row], models: new Map([[row.id, { parent: "microsoft.graph." + parent }]]),
    resourcePages: new Map([["beta:resources/" + resource + ".md", text]]),
    operationEvidence: new Map([[row.id, { url: "https://learn.microsoft.com/graph/api/" + slug + "?view=graph-rest-beta" }]]),
    pageScopes: new Map<string, string[]>([[key, []]]), unsupported: new Set([key]),
    apiRequests: new Map([[key, new Set([request])]]),
  };
}

test("an all-chat delta explicitly directs reply retrieval to distinct operations", () => {
  const path = "/chats/{chat-id}/messages/{chatMessage-id}/replies/delta()";
  const operationId = "chats.chat.messages.chatMessage.replies.delta";
  const row = source("Teams", "GET", path, operationId);
  const input = binding(row, "chatMessageCollectionResponse", "chatmessage", "chatmessage-delta",
    "GET /users/{}/chats/getAllMessages/delta", "(../api/chatmessage-delta.md) (../api/chatmessage-list-replies.md) (../api/chatmessage-get.md)");
  for (const [slug, suffix] of [["chatmessage-list-replies", ""], ["chatmessage-get", "/{}"]] as const) {
    const key = "beta:api/" + slug + ".md";
    input.pageScopes.set(key, ["ChannelMessage.Read.All", "Chat.Read", "Chat.ReadWrite", "Group.Read.All", "Group.ReadWrite.All"]);
    input.apiRequests.set(key, new Set(["GET /teams/{}/channels/{}/messages/{}/replies" + suffix]));
  }
  const result = eligibility(input)[0];
  assert.equal(result?.kind, "excluded");
  const tasks = ["ListReplies", "GetReplies"].map(name => ({ sourceId: "beta:chats.messages." + name, kind: "pending" }));
  assertEligibleCounterparts([result, ...tasks]);
  for (const task of tasks) assert.throws(() => assertEligibleCounterparts([result, task]), /missing user task/);
  const other = source("Teams", "GET", "/chats/{chat-id}/messages/delta()", "chats.chat.messages.delta");
  assert.equal(operationConflict(other, input, new Set()), undefined);
  const pages = new Map([
    ["site-getallsites", "List sites across geographies in an organization."],
    ["chatmessage-delta", "To get the replies for a message, use the [list message replies](chatmessage-list-replies.md) " +
      "or the [get message reply](chatmessage-get.md) operations."],
  ]);
  const paths = { [path]: { get: { operationId, description: "Get replies" } } };
  assert.throws(() => assertOperationDescriptions("beta", paths, pages), /review operation description beta:chats.chat.messages/);
  assert.throws(() => assertOperationDescriptions("beta", paths, new Map()), /message delta guidance/);
});

test("getAllSites requires the precise organization inventory operation and keeps the group site", () => {
  const row = source("SharePoint", "GET", "/groups/{group-id}/sites/getAllSites()", "groups.group.sites.getAllSites");
  const input = binding(row, "siteCollectionResponse", "site", "site-getallsites", "GET /sites/getAllSites",
    "[List sites across geographies]: ../api/site-getallsites.md");
  const result = eligibility(input)[0];
  assert.equal(result?.kind, "excluded");
  assert.throws(() => assertEligibleCounterparts([result]), /missing user task/);
  assert.throws(() => eligibility({ ...input, unsupported: new Set() }), /denial/);
  assert.throws(() => eligibility({ ...input, sources: [{ ...row, path: "/groups/{group-id}/sites/delta()" }] }), /selector/);
  assert.throws(() => eligibility({ ...input, operationEvidence: new Map() }), /operation URL/);
});

test("Appointment scheduling stays separate from the denied Bookings staff method", () => {
  const row = source("Cross-workload review", "POST", "/solutions/bookingBusinesses/{bookingBusiness-id}/getStaffAvailability",
    "solutions.bookingBusinesses.bookingBusiness.getStaffAvailability");
  const request = "POST /solutions/bookingbusinesses/{}/getStaffAvailability";
  const input = binding(row, "bookingBusiness", "bookingbusiness", "bookingbusiness-getstaffavailability", request);
  assert.equal(eligibility(input)[0]?.kind, "excluded");
  assert.throws(() => eligibility({ ...input, unsupported: new Set() }), /denial/);
  const apiRequests = new Map(input.apiRequests).set("beta:api/new.md", new Set([request]));
  assert.throws(() => eligibility({ ...input, apiRequests }), /contradictory staff page/);
});

test("the targeted-message export cannot be inferred from an unlinked user function", () => {
  const row = source("Teams", "GET", "/me/teamwork/getAllTargetedMessages()", "me.teamwork.getAllTargetedMessages");
  const input = binding(row, "userTeamwork", "userteamwork", "userteamwork-getalltargetedmessages",
    "GET /users/{}/teamwork/getAllTargetedMessages");
  assert.equal(eligibility(input)[0]?.kind, "excluded");
  assert.throws(() => eligibility({ ...input, operationEvidence: new Map() }), /operation URL/);
  assert.throws(() => eligibility({ ...input, models: new Map() }), /operation binding/);
  assert.throws(() => eligibility({ ...input, resourcePages: new Map() }), /resource evidence/);
});
