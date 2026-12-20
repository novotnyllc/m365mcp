import assert from "node:assert/strict";
import test from "node:test";
import { checkHostedType } from "../src/teams-text.ts";
import { defineRead } from "../src/contracts.ts";
import { pendingTeamsReads } from "../src/reads/teams.ts";
import { validateConsumers } from "../src/references.ts";

const common = {
  method: "GET", version: "v1.0", effect: "read", topic: "teams.chats", source: "Teams", revision: "1",
  terms: "messages", label: { en: "Show", es: "Mostrar", ja: "表示" }, description: "Show details.",
  target: "chats", paging: "single", skipSelect: true,
} as const;
const chatId = "19:example@thread.v2";
const chat = { kind: "teams.chat", from: ["teams.chats"] };
const nullable = { nullable: "string" } as const;
const message = {
  ...common, teamsText: true, op: "teams.chatMessage", operationId: "chats.GetMessages",
  documentation: "chatmessage-get", path: "/chats/{chat-id}/messages/{chatMessage-id}", scope: "Chat.Read",
  args: { chatId: "teamsChatId", messageId: "id" }, ids: { "chat-id": "chatId", "chatMessage-id": "messageId" },
  example: { chatId, messageId: "123" }, matchArgs: { chatId: "chatId" },
  consumes: { chatId: chat, messageId: { kind: "teams.chatMessage", from: ["teams.chatMessages", "teams.pinnedMessages"], parents: ["chatId"] } },
  fields: { id: "id", text: "string", createdDateTime: nullable, lastModifiedDateTime: nullable,
    mentions: [{ mentionText: "string" }], attachments: [{ name: nullable, contentType: nullable }] },
} as const;
const raw = {
  id: "123", chatId, messageType: "message", deletedDateTime: null, createdDateTime: "2026-12-12T04:00:00Z",
  lastModifiedDateTime: null, body: { contentType: "html", content: '<p>Hello <at id="1">you</at></p>' +
    '<p><a href="https://invalid/">hidden</a><script>hidden</script><img src="hidden"><x>hidden</x>Read this.</p>' },
  mentions: [{ mentionText: "you", mentioned: { user: { id: "hidden" } } }],
  attachments: [{ name: "file.txt", contentType: "text/plain", contentUrl: "https://invalid/", content: "hidden" }],
  webUrl: "hidden", text: "hidden",
};

test("Teams message text is generated only from a verified message in the selected chat", () => {
  const read = defineRead(message);
  assert.equal(JSON.parse(read.transport.preconditions).teamsText, true);
  assert.throws(() => read.references?.parse(message.example), { code: "invalid_arguments" });
  assert.deepEqual(read.right.requiresAny, [["teams.chats"], ["teams.chatMessages", "teams.pinnedMessages"]]);
  const { project, url } = read.plan(message.example);
  assert.equal(url.search, "");
  assert.deepEqual(project(raw), { id: "123", text: "Hello you\nRead this.", createdDateTime: raw.createdDateTime,
    lastModifiedDateTime: null, mentions: [{ mentionText: "you" }], attachments: [{ name: "file.txt", contentType: "text/plain" }] });
  const plain = (content: string) => ({ content, contentType: "text" });
  assert.equal(project({ ...raw, body: plain("x".repeat(4096)) }).text, "x".repeat(4096));
  for (const change of [
    { chatId: "other" }, { id: "wrong" }, { messageType: "systemEventMessage" }, { deletedDateTime: "now" },
    { policyViolation: {} }, { replyToId: "123" }, { channelIdentity: {} },
    { eventDetail: {} }, { body: { contentType: "other", content: "unknown" } }, { body: plain("<p>html</p>") },
    { body: { contentType: "html", content: "<span hidden>hidden</span>" } },
    { body: { contentType: "html", content: "<b>&lt;script&gt;</b>" } },
    { body: plain("https://invalid/") }, { createdDateTime: "hidden" }, { mentions: [{ mentionText: "sig=hidden" }] },
    { attachments: [{ name: "file", contentType: "text/html?authkey=hidden" }] },
  ]) assert.throws(() => project({ ...raw, ...change }), { code: "provider_error" });
  for (const body of [plain("x".repeat(4097)), { contentType: "html", content: "<script>" + "é".repeat(32768) + "</script>ok" }]) {
    assert.throws(() => project({ ...raw, body }), { code: "too_large" });
  }
  for (const change of [
    { teamsText: undefined }, { scope: "Chat.ReadBasic" }, { matchArgs: undefined },
    { fields: { ...message.fields, webUrl: "string" } as const },
    { consumes: { ...message.consumes, messageId: { ...message.consumes.messageId, parents: [] } } },
  ]) assert.throws(() => defineRead({ ...message, ...change }));
});

test("only an in-tenant AAD chat participant can supply a protected user reference", () => {
  const member = {
    ...common, teamsUser: true, op: "teams.chatMember", operationId: "chats.GetMembers",
    documentation: "chat-get-members", path: "/chats/{chat-id}/members/{conversationMember-id}", scope: "Chat.ReadBasic",
    args: { chatId: "teamsChatId", memberId: "id" }, ids: { "chat-id": "chatId", "conversationMember-id": "memberId" },
    example: { chatId, memberId: "abc" },
    consumes: { chatId: chat, memberId: { kind: "teams.chatMember", from: ["teams.chatMembers"], parents: ["chatId"] } },
    fields: { id: "id", displayName: nullable, roles: [nullable], userId: "guid" },
    produces: { field: "userId", kind: "teams.participant" },
  } as const;
  const tid = "12345678-1234-1234-1234-123456789abc";
  const row = { id: "abc", displayName: null, roles: [], userId: "22345678-1234-1234-1234-123456789abc",
    tenantId: tid, "@odata.type": "#microsoft.graph.aadUserConversationMember" };
  const read = defineRead(member);
  const { project } = read.plan(member.example, { tid });
  assert.deepEqual(project(row), { id: "abc", displayName: null, roles: [], userId: row.userId });
  for (const change of [{ tenantId: row.userId }, { userId: "abc" }, { "@odata.type": "unknown" }]) {
    assert.throws(() => project({ ...row, ...change }), { code: "provider_error" });
  }
  assert.throws(() => read.plan(member.example).project(row), { code: "provider_error" });
  assert.throws(() => defineRead({ ...member, teamsUser: undefined }));
});


test("hosted lists reject unexpected bytes and non-null write-only content types", () => {
  checkHostedType({});
  checkHostedType({ contentType: null, contentBytes: null });
  for (const row of [{ contentType: "image/png" }, { contentType: "https://example.invalid" }, { contentBytes: "secret" }]) {
    assert.throws(() => checkHostedType(row), { code: "provider_error" });
  }
});

test("chat pins must be unexpanded, sealed and scoped to their original chat", () => {
  const pins = {
    ...common, op: "teams.pinnedMessages", operationId: "chats.ListPinnedMessages", path: "/chats/{chat-id}/pinnedMessages",
    documentation: "chat-list-pinnedmessages", scope: "Chat.Read", paging: "page", skipTop: true, args: { chatId: "teamsChatId" },
    example: { chatId }, ids: { "chat-id": "chatId" }, consumes: { chatId: chat }, fields: { id: "id" },
    produces: { field: "id", kind: "teams.chatMessage" },
  } as const;
  assert.equal(defineRead(pins).plan({ chatId }).url.search, "");
  for (const change of [
    { produces: undefined }, { fields: { id: "id", message: { body: "string" } } as const },
    { consumes: { chatId: { kind: "teams.chat", from: ["teams.chatViews"] } } }, { scope: "Chat.ReadBasic" },
  ]) assert.throws(() => defineRead({ ...pins, ...change }));
  const other = { ...message.consumes.messageId, from: ["teams.chatHosted"] };
  assert.throws(() => defineRead({ ...message, consumes: { ...message.consumes, messageId: other } }));
});

test("only the reviewed reply inline lookup can require a fifth reference", () => {
  const detail = pendingTeamsReads.find(r => r.operation.op === "teams.replyHostedItem");
  assert.ok(detail);
  const { operationId, path, documentation, scope, preconditions } = detail.transport;
  const { consumes, args, ids } = JSON.parse(preconditions);
  const descriptor = { ...common, target: "teams", op: "teams.replyHostedItem", operationId, path, documentation,
    scope, consumes, args, ids, fields: { id: "id" }, example: { teamId: "12345678-1234-1234-1234-123456789abc",
      channelId: "19:example@thread.tacv2", messageId: "1", replyId: "2", hostedId: "abc" } } as const;
  assert.deepEqual(defineRead(descriptor).transport, detail.transport);
  assert.throws(() => validateConsumers(consumes, Object.keys(args)), { code: "invalid_arguments" });
  for (const change of [
    { op: "teams.another" }, { scope: "Chat.Read" }, { path: path + "/$value" },
    { fields: { id: "id", contentBytes: "string" } as const },
    { consumes: { ...consumes, hostedId: { ...consumes.hostedId, parents: ["messageId", "replyId"] } } },
    { consumes: { ...consumes, replyId: { ...consumes.replyId, from: ["teams.posts"] } } },
  ]) assert.throws(() => defineRead({ ...descriptor, ...change }));
});

test("the channel access function never accepts an alternate tenant, user selector or channel source", () => {
  const access = {
    ...common, op: "teams.myChannelAccess", target: "teams", teamsSelf: true,
    operationId: "teams.team.channels.channel.doesUserHaveAccess", scope: "ChannelMember.Read.All",
    documentation: "channel-doesuserhaveaccess", fields: { value: "boolean" },
    path: "/teams/{team-id}/channels/{channel-id}/doesUserHaveAccess(userId='@userId',tenantId='@tenantId',userPrincipalName='@userPrincipalName')",
    ids: { "team-id": "teamId", "channel-id": "channelId" }, args: { teamId: "guid", channelId: "teamsChannelId" },
    consumes: {
      teamId: { kind: "teams.team", from: ["teams.joined"] },
      channelId: { kind: "teams.channel", from: ["teams.channels", "teams.primaryChannel"], parents: ["teamId"] },
    },
    example: { teamId: "12345678-1234-1234-1234-123456789abc", channelId: "19:example@thread.tacv2" },
  } as const;
  const read = defineRead(access);
  const tid = "22345678-1234-1234-1234-123456789abc", oid = "32345678-1234-1234-1234-123456789abc";
  for (const identity of [{ tid }, { oid }, { tid, oid: "not-guid" }, { oid, tid: "not-guid" }]) {
    assert.throws(() => read.plan(access.example, identity), { code: "unavailable" });
  }
  for (const change of [
    { teamsSelf: undefined }, { op: "teams.other" }, { scope: "ChannelMember.ReadWrite.All" },
    { path: access.path.replace("@userId", oid) }, { fields: { value: "string" } as const },
    { consumes: { ...access.consumes, channelId: { ...access.consumes.channelId, from: ["teams.incomingChannels"] } } },
    { args: { ...access.args, userId: "guid" } as const },
  ]) assert.throws(() => defineRead({ ...access, ...change }));
});

test("Teams settings require the private signed-in selector and an exact locale-only projection", () => {
  const locale = { ...common, op: "teams.myLocale", target: "users", scope: "UserTeamwork.Read", teamsSelf: true,
    path: "/users/{user-id}/teamwork", operationId: "users.GetTeamwork", documentation: "userteamwork-get",
    example: {}, fields: { locale: "string" } } as const;
  assert.throws(() => defineRead(locale).plan({}), { code: "unavailable" });
  for (const change of [{ teamsSelf: undefined }, { scope: "User.Read.All" },
    { path: "/me/teamwork" }, { fields: { locale: "string", userId: "string" } as const }]) {
    assert.throws(() => defineRead({ ...locale, ...change }));
  }
});

test("user chat messages can never become an arbitrary user or delegated Inbox read", () => {
  const spec = {
    ...message, op: "teams.userMessage", teamsSelf: true, target: "users", path: "/users/{user-id}" + message.path,
    operationId: "users.chats.GetMessages", consumes: {
      chatId: { kind: "teams.chat", from: ["teams.chatViews"] },
      messageId: { kind: "teams.userMessage", from: ["teams.userMessages"], parents: ["chatId"] },
    },
  } as const;
  const identity = { oid: "52345678-1234-4123-8123-123456789abc", tid: "42345678-1234-4123-8123-123456789abc" };
  const read = defineRead(spec);
  assert.throws(() => read.plan(spec.example));
  assert.throws(() => read.plan(spec.example, { ...identity, oid: "unverified" }));
  assert.equal(read.plan(spec.example, identity).project(raw).text, "Hello you\nRead this.");
  for (const change of [
    { teamsSelf: undefined }, { teamsText: undefined }, { path: "/users/{user-id}/messages/{message-id}" },
    { path: spec.path + "/content" }, { scope: "Mail.Read.Shared" }, { matchArgs: undefined },
    { consumes: message.consumes }, { source: "Mail" }, { args: { ...spec.args, userId: "guid" } as const },
    { fields: { ...spec.fields, webUrl: "string" } as const },
  ]) assert.throws(() => defineRead({ ...spec, ...change }));
});

test("only the signed-in custom section picker can supply an item selector", () => {
  const spec = {
    ...common, version: "beta", op: "teams.sectionItems", topic: "teams.sections", target: "users",
    path: "/users/{user-id}/teamwork/sections/{teamworkSection-id}/items", scope: "TeamworkSection.Read",
    operationId: "users.teamwork.sections.ListItems", documentation: "teamworksection-list-items",
    paging: "page", skipTop: true, teamsSelf: true, args: { sectionId: "id" }, ids: { "teamworkSection-id": "sectionId" },
    consumes: { sectionId: { kind: "teams.section", from: ["teams.sections"] } }, example: { sectionId: "selected" },
    fields: { itemType: "string", createdDateTime: "string", lastModifiedDateTime: "string" },
  } as const;
  assert.deepEqual(defineRead(spec).right.requiresAny, [["teams.sections"]]);
  for (const change of [
    { teamsSelf: undefined }, { skipTop: undefined }, { skipSelect: undefined }, { scope: "TeamworkSection.ReadWrite" },
    { version: "v1.0" as const }, { consumes: { sectionId: chat } }, { fields: { ...spec.fields, id: "id" } as const },
  ]) assert.throws(() => defineRead({ ...spec, ...change }));
});
