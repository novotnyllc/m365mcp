import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { defineRead } from "../../src/contracts.ts";
import { scheduleReads } from "../../src/reads/teams-schedule.ts";
import { scheduleSpecs } from "../../src/teams-schedule.ts";
import { evidenceReads, extraReads } from "../../src/registry.ts";
import { channelRosterReads, familyTeamsReads, heldTeamsReads, pendingTeamsReads, reads as existing } from "../../src/reads/teams.ts";
import { MailReader, type GraphGrant, type Page } from "../../src/transport.ts";

const reads = [...existing, ...pendingTeamsReads, ...heldTeamsReads, ...familyTeamsReads, ...channelRosterReads, ...scheduleReads];
const team = "12345678-1234-4123-8123-123456789abc";
const channel = "19:demo@thread.tacv2";
const chat = "19:meeting_demo@thread.v2";
const teamPath = "/teams/" + team;
const channelPath = teamPath + "/channels/19%3Ademo%40thread.tacv2";
const chatPath = "/chats/19%3Ameeting_demo%40thread.v2";
const post = "1620000000000";
const channelIdentity = { teamId: team, channelId: channel };
const member = { displayName: "Example", roles: ["owner"] };
const metadata = {
  messageType: "message", createdDateTime: "2026-01-01T00:00:00Z",
  lastModifiedDateTime: "2026-01-01T10:00:00Z", deletedDateTime: null,
};
const extra = {
  "@odata.id": "https://example.test/hidden", "@microsoft.graph.originalSourceMembershipUrl": "hidden",
  tenantId: "hidden", userId: "hidden", email: "hidden", webUrl: "hidden", statusMessage: { message: "hidden" },
  body: { content: "hidden" }, from: { user: { displayName: "hidden" } }, mentions: ["hidden"],
  attachments: [{ contentUrl: "hidden" }], replies: ["hidden"], lastMessagePreview: "hidden",
};

function fixture(t: TestContext) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const records = new Map<string, string>();
  const reader = new MailReader(() => ({
    async put(_, data) {
      const key = String(records.size + 1).padStart(30, "a");
      records.set(key, data);
      return key;
    },
    async get(_, key) { return records.get(key); },
  }), { exec(q, ...args) { return db.prepare(q).all(...args); } }, reads);
  const grant: GraphGrant = {
    identity: { tid: "tenant", oid: "subject" }, clientId: "client", lineage: "test", generation: 1,
    revision: 1, rev: "current", policyVersion: "v1", rights: reads.map(r => r.right),
    recheck() {}, async dispatch(_, prepare) { return prepare("synthetic")(); },
  };
  const calls: Request[] = [];
  let response: unknown;
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    calls.push(request);
    return Response.json(response);
  });
  async function request(op: string, args: object, path: string, query: Record<string, string>, result: unknown, cursor?: string) {
    response = result;
    const before = calls.length;
    const page = await reader.read(grant, op, args, cursor);
    assert.equal(calls.length, before + 1);
    const call = calls[before];
    assert.ok(call);
    const url = new URL(call.url);
    assert.equal(call.method, "GET");
    assert.equal(call.redirect, "manual");
    const version = /^teams\.(?:section|channelTag|accessMember)/.test(op) ? "beta" : "v1.0";
    assert.equal(url.origin + url.pathname, "https://graph.microsoft.com/" + version + path);
    assert.deepEqual(Object.fromEntries(url.searchParams), query);
    assert.doesNotMatch(JSON.stringify(page), /hidden|@odata|https?:|19:|12345678-/);
    return page;
  }
  async function denied(op: string, args: object, allowed: GraphGrant = grant) {
    const before = calls.length;
    await assert.rejects(reader.read(allowed, op, args));
    assert.equal(calls.length, before);
  }
  async function wrongResponse(op: string, args: object, row: object) {
    return badPage(op, args, { value: [row] }, "provider_error");
  }
  async function badPage(op: string, args: object, page: object, code: string) {
    response = page;
    const before = calls.length;
    await assert.rejects(reader.read(grant, op, args), { code });
    assert.equal(calls.length, before + 1);
  }
  return { grant, request, denied, wrongResponse, badPage };
}
type Fixture = ReturnType<typeof fixture>;

function reference(page: Page, index = 0) {
  const value = page.items[index]?.id;
  assert.ok(typeof value === "string" && value.startsWith("ref_"));
  return value;
}

async function joinedTeam({ request }: Fixture) {
  const joined = await request("teams.joined", {}, "/me/joinedTeams", {}, {
    value: [team, "22345678-1234-4123-8123-123456789abc"].map(id => ({
      ...extra, id, displayName: "Team", description: "hidden", isArchived: false,
    })),
  });
  const teamId = reference(joined);
  assert.deepEqual(joined.items[0], { id: teamId, displayName: "Team", isArchived: false });
  return { teamId, otherTeam: reference(joined, 1) };
}

async function hosted(f: Fixture) {
  const { teamId, otherTeam } = await joinedTeam(f);
  const page = await f.request("teams.channels", { teamId }, teamPath + "/channels",
    { $select: "id,displayName,membershipType" },
    { value: [channel, "19:other@thread.tacv2"].map(id => ({
      ...extra, id, displayName: "Design", membershipType: "private",
    })) });
  const channelId = reference(page);
  assert.deepEqual(page.items[0], { id: channelId, displayName: "Design", membershipType: "private" });
  return { teamId, channelId, otherTeam, otherChannel: reference(page, 1) };
}

async function ownChat(f: Fixture) {
  const details = { chatType: "meeting", createdDateTime: metadata.createdDateTime, lastUpdatedDateTime: metadata.lastModifiedDateTime };
  const chats = await f.request("teams.chats", { limit: 3 }, "/chats", { $top: "3" },
    { value: [{ ...extra, ...details, id: chat, topic: "hidden" }] });
  const chatId = reference(chats);
  assert.deepEqual(chats.items, [{ id: chatId, ...details }]);
  return chatId;
}

test("only the current user's presence and direct team references are available", async t => {
  const f = fixture(t);
  const state = { availability: "Available", activity: "Available" };
  const result = await f.request("teams.presence", {}, "/me/presence", {}, { ...state, ...extra, id: "hidden" });
  assert.deepEqual(result, { items: [state], complete: true });
  await f.denied("teams.presence", { userId: team });
  await f.denied("teams.joined", { limit: 1 });
  await f.denied("teams.joined", { tenantId: team });
  const { teamId } = await joinedTeam(f);
  const members = await f.request("teams.members", { teamId, limit: 2 }, teamPath + "/members",
    { $select: "displayName,roles", $top: "2" }, { value: [{ ...member, ...extra, id: "hidden" }] });
  assert.deepEqual(members.items, [member]);
  await f.denied("teams.members", { teamId: team });
  await f.denied("teams.members", { teamId }, {
    ...f.grant, rights: f.grant.rights.filter(right => right.id !== "teams.joined"),
  });
});

test("hosted, primary and incoming channel metadata retain different authority", async t => {
  const f = fixture(t);
  const { teamId, channelId, otherTeam } = await hosted(f);
  const incoming = await f.request("teams.incomingChannels", { teamId }, teamPath + "/incomingChannels",
    { $select: "displayName,membershipType" },
    { value: [{ ...extra, id: channel, displayName: "Other team", membershipType: "shared" }] });
  assert.deepEqual(incoming.items, [{ displayName: "Other team", membershipType: "shared" }]);
  const primary = await f.request("teams.primaryChannel", { teamId }, teamPath + "/primaryChannel",
    { $select: "id,displayName,membershipType" },
    { ...extra, id: "19:skypespaces_example@thread.skype", displayName: "Main", membershipType: "standard" });
  assert.ok(reference(primary));
  const direct = await f.request("teams.channelMembers", { teamId, channelId }, channelPath + "/members",
    { $select: "id,displayName,roles", $top: "5" }, { value: [{ ...member, ...extra, id: "member=" }] });
  const all = await f.request("teams.allChannelMembers", { teamId, channelId }, channelPath + "/allMembers",
    { $select: "displayName,roles" }, { value: [{ ...member, ...extra }] });
  assert.deepEqual(direct.items, [{ id: reference(direct), ...member }]);
  assert.deepEqual(all.items, [member]);
  await f.denied("teams.channelMembers", { teamId: otherTeam, channelId });
  await f.denied("teams.allChannelMembers", { teamId, channelId }, {
    ...f.grant, rights: f.grant.rights.filter(right => right.id !== "teams.allChannelMembers"),
  });
  await f.denied("teams.channels", { teamId, $expand: "messages" });
});

test("own chat handles cannot address team channels or a different chat", async t => {
  const f = fixture(t);
  const chatId = await ownChat(f);
  const { teamId, channelId } = await hosted(f);
  const members = await f.request("teams.chatMembers", { chatId }, chatPath + "/members", {},
    { value: [{ ...member, ...extra, id: "member=" }] });
  assert.deepEqual(members.items, [{ id: reference(members), ...member }]);
  const message = { ...metadata, ...extra, chatId: chat, id: post };
  const result = await f.request("teams.chatMessages", { chatId }, chatPath + "/messages",
    { $top: "5" }, { value: [message] });
  assert.deepEqual(result.items, [{ id: reference(result), ...metadata }]);
  await f.wrongResponse("teams.chatMessages", { chatId }, { ...message, chatId: "19:other@thread.v2" });
  await f.denied("teams.chatMessages", { chatId: channelId });
  await f.denied("teams.chatMessages", { chatId: chat });
  await f.denied("teams.posts", { teamId, channelId: chatId });
  await f.denied("teams.chatMessages", { chatId }, {
    ...f.grant, rights: f.grant.rights.filter(right => right.id !== "teams.chatMessages"),
  });
});

test("channel posts and replies verify the parent chain and withhold content and routing fields", async t => {
  const f = fixture(t);
  const { teamId, channelId, otherChannel } = await hosted(f);
  const args = { teamId, channelId };
  const row = { ...metadata, ...extra, channelIdentity, id: post };
  const posts = await f.request("teams.posts", args, channelPath + "/messages", { $top: "5" }, { value: [row] });
  const messageId = reference(posts);
  assert.deepEqual(posts.items, [{ id: messageId, ...metadata }]);
  const ids = { ...args, messageId };
  const replies = await f.request("teams.replies", ids, channelPath + "/messages/" + post + "/replies",
    { $top: "5" }, { value: [{ ...row, id: "1620000000001", replyToId: post }] });
  assert.deepEqual(replies.items, [{ id: reference(replies), ...metadata }]);
  await f.denied("teams.replies", { ...ids, channelId: otherChannel });
  await f.denied("teams.replies", { ...ids, messageId: post });
  await f.denied("teams.replies", ids, { ...f.grant, identity: { ...f.grant.identity, oid: "different" } });
  await f.wrongResponse("teams.replies", ids, { ...row, replyToId: "wrong" });
  await f.wrongResponse("teams.posts", args, { ...row, channelIdentity: { ...channelIdentity, teamId: "wrong" } });
  await f.wrongResponse("teams.posts", args, { ...row, channelIdentity: { ...channelIdentity, channelId: chat } });
});

test("queryless lists reject oversized results and unsupported identifier shapes", async t => {
  const f = fixture(t);
  const value = Array.from({ length: 11 }, () => ({ id: team, displayName: "Team", isArchived: null }));
  await f.badPage("teams.joined", {}, { value }, "too_large");
  const details = { chatType: "oneOnOne", createdDateTime: null, lastUpdatedDateTime: null };
  for (const id of [channel, "19:chat%2Fother@thread.v2", "19:chat/other@thread.v2", "unknown"]) {
    await f.wrongResponse("teams.chats", {}, { ...details, id });
  }
  const id = team + "_22345678-1234-4123-8123-123456789abc";
  const page = await f.request("teams.chats", {}, "/chats", { $top: "5" },
    { value: [{ ...details, id: "19:" + id + "@unq.gbl.spaces" }] });
  assert.ok(reference(page));
});

test("a chat continuation preserves the source thread and exposes only a cursor", async t => {
  const f = fixture(t);
  const args = { chatId: await ownChat(f), limit: 1 };
  const path = "/chats/" + chat + "/messages";
  const next = "https://graph.microsoft.com/v1.0" + path + "?$top=1&$skiptoken=opaque";
  const value = [{ ...metadata, chatId: chat, id: post, ...extra }];
  const page = await f.request("teams.chatMessages", args, chatPath + "/messages",
    { $top: "1" }, { value, "@odata.nextLink": next });
  assert.ok(page.cursor && !page.complete);
  assert.deepEqual(page.items, [{ id: reference(page), ...metadata }]);
  const final = await f.request("teams.chatMessages", args, path, { $top: "1", $skiptoken: "opaque" },
    { value }, page.cursor);
  assert.deepEqual(final, { items: [{ id: reference(final), ...metadata }], complete: true });
  for (const link of [next.replace(chat, "19:other@thread.v2"), next.replace("$top=1&", "")]) {
    await f.badPage("teams.chatMessages", args, { value, "@odata.nextLink": link }, "provider_error");
  }
});

test("channel post paging requires the original bound query and one canonical token range", async t => {
  const f = fixture(t);
  const { teamId, channelId } = await hosted(f);
  const args = { teamId, channelId };
  const token = JSON.stringify([{ token: "+RID:~opaque==#RT:1", range: { min: "00000000000001", max: "00000000000010" } }]);
  const path = channelPath + "/messages";
  const next = "https://graph.microsoft.com/v1.0" + path + "?$top=5&$skiptoken=" + encodeURIComponent(token);
  const page = await f.request("teams.posts", args, path, { $top: "5" }, { value: [], "@odata.nextLink": next });
  assert.ok(page.cursor);
  await f.request("teams.posts", args, path, { $top: "5", $skiptoken: token }, { value: [] }, page.cursor);
  await f.badPage("teams.posts", args, { value: [], "@odata.nextLink": next.replace("$top=5&", "") }, "provider_error");
});

test("shared teams stay local to the hosted channel and cannot substitute a joined team or a direct membership", async t => {
  const f = fixture(t);
  const { teamId, channelId, otherChannel } = await hosted(f);
  const args = { teamId, channelId };
  const raw = "32345678-1234-4123-8123-123456789abc";
  const shared = { id: raw, displayName: "Partner team", isHostTeam: false };
  const list = await f.request("teams.sharedWith", args, channelPath + "/sharedWithTeams",
    { $select: "id,displayName,isHostTeam" }, { value: [{ ...shared, ...extra }] });
  const sharedTeamId = reference(list);
  const ids = { ...args, sharedTeamId };
  const path = channelPath + "/sharedWithTeams/" + raw;
  const result = await f.request("teams.sharedTeam", ids, path, {}, { ...shared, ...extra });
  assert.deepEqual(result.items, [{ ...shared, id: sharedTeamId }]);
  assert.deepEqual(list.items, result.items);
  const allowed = await f.request("teams.allowedMembers", ids, path + "/allowedMembers",
    { $select: "displayName,roles" }, { value: [{ ...member, ...extra, id: "hidden" }] });
  assert.deepEqual(allowed.items, [member]);
  await f.denied("teams.allowedMembers", { ...ids, channelId: otherChannel });
  await f.denied("teams.allowedMembers", { ...ids, sharedTeamId: raw });
  await f.denied("teams.channelMember", { ...args, memberId: sharedTeamId });
  await f.denied("teams.channels", { teamId: sharedTeamId });
  await f.badPage("teams.sharedTeam", ids, { ...shared, id: team }, "provider_error");
  await f.denied("teams.sharedTeam", ids, {
    ...f.grant, rights: f.grant.rights.filter(r => r.id !== "teams.sharedWith"),
  });
});

test("team and channel details retain hosted, incoming and direct role boundaries", async t => {
  const f = fixture(t);
  const { teamId, channelId, otherTeam, otherChannel } = await hosted(f);
  const args = { teamId, channelId };
  const info = { displayName: "Team", isArchived: false };
  const joined = await f.request("teams.team", { teamId }, teamPath, { $select: "id,displayName,isArchived" },
    { id: team, ...extra, ...info });
  assert.deepEqual(joined.items, [{ id: teamId, ...info }]);
  const details = { displayName: "Design", membershipType: "private" };
  const all = await f.request("teams.allChannels", { teamId }, teamPath + "/allChannels",
    { $select: "displayName,membershipType" }, { value: [{ ...details, ...extra, id: channel }] });
  assert.deepEqual(all.items, [details]);
  const result = await f.request("teams.channel", args, channelPath,
    { $select: "id,displayName,membershipType,isArchived" }, { ...details, ...extra, id: channel, isArchived: false });
  assert.deepEqual(result.items, [{ ...details, id: channelId, isArchived: false }]);
  await f.denied("teams.channel", { teamId: otherTeam, channelId });
  const row = { ...member, id: "member=", ...extra };
  const roster = await f.request("teams.channelMembers", args, channelPath + "/members",
    { $select: "id,displayName,roles", $top: "5" }, { value: [row] });
  const memberId = reference(roster);
  const direct = await f.request("teams.channelMember", { ...args, memberId }, channelPath + "/members/member%3D", {}, row);
  assert.deepEqual(direct.items, [{ id: memberId, ...member }]);
  await f.denied("teams.channelMember", { ...args, memberId, channelId: otherChannel });
  await f.badPage("teams.channelMember", { ...args, memberId }, { ...row, id: "other" }, "provider_error");
});

async function thread(f: Fixture) {
  const { teamId, channelId, otherChannel } = await hosted(f);
  const chatId = await ownChat(f);
  const args = { teamId, channelId };
  const row = { ...metadata, channelIdentity, id: post };
  const posts = await f.request("teams.posts", args, channelPath + "/messages", { $top: "5" },
    { value: [row, { ...row, id: "other" }] });
  const inPost = { ...args, messageId: reference(posts) };
  const postPath = channelPath + "/messages/" + post;
  const replies = await f.request("teams.replies", inPost, postPath + "/replies",
    { $top: "5" }, { value: [{ ...row, id: "reply", replyToId: post }] });
  const messages = await f.request("teams.chatMessages", { chatId }, chatPath + "/messages",
    { $top: "5" }, { value: [{ ...metadata, chatId: chat, id: post }] });
  return { inPost, inReply: { ...inPost, replyId: reference(replies) }, inChat: { chatId, messageId: reference(messages) },
    postPath, replyPath: postPath + "/replies/reply", messagePath: chatPath + "/messages/" + post,
    otherChannel, otherPost: reference(posts, 1) };
}

test("inline references conceal embedded locations and retain the chat, post or reply chain", async t => {
  const f = fixture(t);
  const a = await thread(f);
  const id = Buffer.from("https://example.test/hidden").toString("base64url");
  const data = { value: [{ id, contentType: null, contentBytes: null, contentUrl: "hidden" }] };
  for (const [op, args, path] of [
    ["teams.chatHosted", a.inChat, a.messagePath], ["teams.postHosted", a.inPost, a.postPath],
    ["teams.replyHosted", a.inReply, a.replyPath],
  ] as const) {
    const result = await f.request(op, args, path + "/hostedContents", {}, data);
    assert.deepEqual(result.items, [{ id: reference(result) }]);
    assert.ok(!JSON.stringify(result).includes(id));
    const item = op + "Item";
    const input = { ...args, hostedId: reference(result) };
    const endpoint = path + "/hostedContents/" + id;
    const detail = await f.request(item, input, endpoint, {}, data.value[0]);
    assert.deepEqual(detail.items, result.items);
    await f.denied(item, { ...args, hostedId: id });
    await f.denied(item, input, { ...f.grant, rights: f.grant.rights.filter(r => r.id !== op) });
    for (const override of [{ id: "other" }, { contentBytes: "hidden" }, { contentType: "image/png" }]) {
      await f.badPage(item, input, { id, ...override }, "provider_error");
    }
    if ("channelId" in args) {
      await f.denied(item, { ...input, channelId: a.otherChannel });
      await f.denied(item, { ...input, messageId: a.otherPost });
    }
    if ("replyId" in args) await f.denied(item, { ...input, replyId: args.messageId });
    await f.wrongResponse(op, args, { id, contentType: "https://example.test/hidden" });
    await f.denied(op, { ...args, limit: 1 });
  }
  await f.denied("teams.replyHosted", { ...a.inReply, messageId: a.otherPost });
  await f.denied("teams.postHosted", { ...a.inPost, channelId: a.otherChannel });
  await f.denied("teams.chatHosted", { ...a.inChat, messageId: a.inPost.messageId });
});

test("chat detail discards meeting links, participants and message previews", async t => {
  const f = fixture(t);
  const chatId = await ownChat(f);
  const details = { topic: null, chatType: "meeting", viewpoint: { isHidden: false } };
  const info = await f.request("teams.chat", { chatId }, chatPath, {},
    { ...details, id: chat, ...extra, viewpoint: { ...details.viewpoint, lastMessageReadDateTime: "hidden" } });
  assert.deepEqual(info.items, [{ id: chatId, ...details }]);
  await f.badPage("teams.chat", { chatId }, { ...details, id: "19:other@thread.v2" }, "provider_error");
});

test("message content stays attached to one selected chat, channel post or reply", async t => {
  const f = fixture(t);
  const a = await thread(f);
  const body = { contentType: "html", content: '<p>Hello <at id="0">Alex</at></p>' +
    '<p><a href="https://example.test/hidden">hidden</a><attachment id="hidden"></attachment>Approved</p>' };
  const raw = {
    ...metadata, ...extra, id: post, body, replyToId: null,
    mentions: [{ mentionText: "Alex", mentioned: { user: { id: "hidden" } } }],
    attachments: [{ name: "Review.docx", contentType: "reference", contentUrl: "https://example.test/hidden", content: "hidden" }],
  };
  const details = { text: "Hello Alex\nApproved", attachments: [{ name: "Review.docx", contentType: "reference" }],
    mentions: [{ mentionText: "Alex" }], createdDateTime: metadata.createdDateTime, lastModifiedDateTime: metadata.lastModifiedDateTime };
  const reply = { ...raw, channelIdentity, id: "reply", replyToId: post };
  for (const [op, args, path, row, expected] of [
    ["teams.chatMessage", a.inChat, a.messagePath, { ...raw, chatId: chat }, a.inChat.messageId],
    ["teams.post", a.inPost, a.postPath, { ...raw, channelIdentity }, a.inPost.messageId],
    ["teams.reply", a.inReply, a.replyPath, reply, a.inReply.replyId],
  ] as const) {
    const result = await f.request(op, args, path, {}, row);
    assert.deepEqual(result.items, [{ ...details, id: expected }]);
    await f.denied(op, args, { ...f.grant, rights: f.grant.rights.filter(r => r.id !== op) });
    await f.badPage(op, args, { ...row, policyViolation: {} }, "provider_error");
    await f.badPage(op, args, { ...row, deletedDateTime: metadata.createdDateTime }, "provider_error");
    await f.badPage(op, args, { ...row, attachments: [{ name: "https://example.test/hidden", contentType: "reference" }] }, "provider_error");
  }
  await f.denied("teams.chatMessage", { ...a.inChat, messageId: a.inPost.messageId });
  await f.denied("teams.reply", { ...a.inReply, messageId: a.otherPost });
  await f.denied("teams.post", { ...a.inPost, channelId: a.otherChannel });
  await f.badPage("teams.reply", a.inReply, { ...reply, replyToId: "other" }, "provider_error");
  await f.badPage("teams.post", a.inPost, { ...raw, channelIdentity, replyToId: "other" }, "provider_error");
  await f.badPage("teams.chatMessage", a.inChat, { ...raw, chatId: "19:other@thread.v2" }, "provider_error");
  await f.badPage("teams.reply", a.inReply, { ...reply, channelIdentity: { teamId: team, channelId: chat } }, "provider_error");
});

test("another person’s presence or joined teams require a protected participant from the same tenant and every producer right", async t => {
  const f = fixture(t);
  const tenantId = "42345678-1234-4123-8123-123456789abc";
  const userId = "52345678-1234-4123-8123-123456789abc";
  f.grant.identity = { tid: tenantId, oid: "62345678-1234-4123-8123-123456789abc" };
  const chatId = await ownChat(f);
  const participant = { ...member, ...extra, userId, tenantId, id: "member=", "@odata.type": "#microsoft.graph.aadUserConversationMember" };
  const roster = await f.request("teams.chatMembers", { chatId }, chatPath + "/members", {}, { value: [participant] });
  const memberId = reference(roster);
  const args = { chatId, memberId };
  const result = await f.request("teams.chatMember", args, chatPath + "/members/member%3D", {}, participant);
  const ref = result.items[0]?.userId;
  assert.ok(typeof ref === "string" && ref.startsWith("ref_") && ref !== memberId);
  assert.deepEqual(result.items, [{ ...member, id: memberId, userId: ref }]);
  const query = { userId: ref };
  const lookup = "teams.participantTeams";
  const basic = { displayName: "Review", isArchived: false };
  const joined = { ...extra, ...basic, tenantId, id: team };
  const teams = await f.request(lookup, query, "/users/" + userId + "/joinedTeams", {}, { value: [joined] });
  assert.deepEqual(teams.items, [basic]);
  for (const change of [{ tenantId: null }, { tenantId: userId }, { displayName: "https://invalid/" }, { "@removed": {} }]) {
    await f.wrongResponse(lookup, query, { ...joined, ...change });
  }
  for (const value of [userId, memberId, chatId]) await f.denied(lookup, { userId: value });
  await f.denied(lookup, { ...query, limit: 1 });
  for (const id of ["teams.chats", "teams.chatMembers", "teams.chatMember", lookup]) {
    await f.denied(lookup, query, { ...f.grant, rights: f.grant.rights.filter(r => r.id !== id) });
  }
  const details = { availability: "Busy", activity: "InAMeeting" };
  const data = { ...extra, ...details, id: userId, workLocation: { source: "hidden" } };
  const presence = await f.request("teams.memberPresence", query, "/users/" + userId + "/presence", {}, data);
  assert.deepEqual(presence.items, [details]);
  const status = "teams.participantStatus";
  const communication = await f.request(status, query, "/communications/presences/" + userId, {}, data);
  assert.deepEqual(communication.items, [{ ...details, id: ref }]);
  await f.denied(status, { userId });
  await f.denied(status, { userId: memberId });
  await f.denied(status, query, { ...f.grant, rights: f.grant.rights.filter(r => r.id !== "teams.chatMember") });
  for (const change of [{ id: tenantId }, { activity: "https://invalid/" }]) {
    await f.badPage(status, query, { ...data, ...change }, "provider_error");
  }
  await f.badPage("teams.memberPresence", query, { ...data, id: tenantId }, "provider_error");
  await f.badPage("teams.chatMember", args, { ...participant, tenantId: userId }, "provider_error");
  await f.badPage("teams.chatMember", args, { ...participant, "@odata.type": "guest" }, "provider_error");
  await f.denied("teams.memberPresence", { userId });
  await f.denied("teams.memberPresence", { userId: memberId });
  await f.denied("teams.memberPresence", { userId: chatId });
  for (const id of ["teams.chats", "teams.chatMembers", "teams.chatMember", "teams.memberPresence"]) {
    await f.denied("teams.memberPresence", query, { ...f.grant, rights: f.grant.rights.filter(r => r.id !== id) });
  }
  await f.denied("teams.memberPresence", query, {
    ...f.grant, rights: f.grant.rights.map(r => r.id === "teams.memberPresence" ? { ...r, scopes: ["Presence.Read"] } : r),
  });
});

test("personal chat visibility references grant detail lookup without authorizing the other chat routes", async t => {
  const f = fixture(t);
  const settings = { chatType: "meeting", lastUpdatedDateTime: metadata.lastModifiedDateTime, viewpoint: { isHidden: true } };
  const row = { ...settings, id: chat, ...extra, topic: null };
  const views = await f.request("teams.chatViews", {}, "/me/chats", { $top: "5" }, { value: [row] });
  const chatId = reference(views);
  assert.deepEqual(views.items, [{ ...settings, id: chatId }]);
  const info = await f.request("teams.chat", { chatId }, chatPath, {}, row);
  assert.deepEqual(info.items, [{ id: chatId, topic: null, chatType: settings.chatType, viewpoint: settings.viewpoint }]);
  await f.denied("teams.chatMessages", { chatId });
  await f.denied("teams.chatMembers", { chatId });
});

test("tab names are selected without app data, external URLs or configuration", async t => {
  const f = fixture(t);
  const chatId = await ownChat(f);
  const { teamId, channelId, otherTeam } = await hosted(f);
  const row = { id: "tab=", displayName: "Planning", webUrl: "hidden", configuration: { contentUrl: "hidden" }, teamsApp: { id: "hidden" } };
  for (const [op, args, path] of [
    ["teams.chatTabs", { chatId }, chatPath], ["teams.channelTabs", { teamId, channelId }, channelPath],
  ] as const) {
    const select = { $select: "id,displayName" };
    const result = await f.request(op, args, path + "/tabs", select, { value: [row] });
    const tabId = reference(result);
    assert.deepEqual(result.items, [{ id: tabId, displayName: "Planning" }]);
    const detail = op === "teams.chatTabs" ? "teams.chatTab" : "teams.channelTab";
    const input = { ...args, tabId };
    const item = await f.request(detail, input, path + "/tabs/tab%3D", select, row);
    assert.deepEqual(item.items, result.items);
    await f.denied(detail, { ...args, tabId: row.id });
    await f.denied(detail, input, { ...f.grant, rights: f.grant.rights.filter(r => r.id !== op) });
    await f.badPage(detail, input, { ...row, id: "different" }, "provider_error");
    if (op === "teams.chatTabs") await f.denied("teams.channelTab", { teamId, channelId, tabId });
    await f.denied(op, { ...args, limit: 2 });
    await f.denied(op, args, { ...f.grant, rights: f.grant.rights.filter(r => r.id !== op) });
  }
  await f.denied("teams.channelTabs", { teamId: otherTeam, channelId });
});

test("pinned chat messages issue references only and do not expand a message", async t => {
  const f = fixture(t);
  const chatId = await ownChat(f);
  const pins = await f.request("teams.pinnedMessages", { chatId }, chatPath + "/pinnedMessages", {},
    { value: [{ id: post, message: { body: "hidden" } }] });
  const messageId = reference(pins);
  assert.deepEqual(pins.items, [{ id: messageId }]);
  const message = { id: post, chatId: chat, ...metadata, body: { contentType: "text", content: "Pinned note" },
    attachments: [], mentions: [] };
  const result = await f.request("teams.chatMessage", { chatId, messageId }, chatPath + "/messages/" + post, {}, message);
  assert.equal(result.items[0]?.text, "Pinned note");
  assert.equal(result.items[0]?.id, messageId);
  await f.denied("teams.chatMessage", { chatId, messageId }, {
    ...f.grant, rights: f.grant.rights.filter(r => r.id !== "teams.pinnedMessages"),
  });
  await f.denied("teams.chatHosted", { chatId, messageId });
  await f.denied("teams.pinnedMessages", { chatId, $expand: "message" });
  await f.denied("teams.pinnedMessages", { chatId: chat });
});

test("my chat list bounds read position, paged metadata and separate text access to that exact thread", async t => {
  const f = fixture(t);
  const viewpoint = { isHidden: false, lastMessageReadDateTime: metadata.createdDateTime };
  const row = { ...extra, id: chat, chatType: "meeting", lastUpdatedDateTime: metadata.lastModifiedDateTime, viewpoint };
  const views = await f.request("teams.chatViews", {}, "/me/chats", { $top: "5" },
    { value: [row, { ...row, id: "19:other@thread.v2" }] });
  const chatId = reference(views);
  const path = "/me" + chatPath;
  const own = await f.request("teams.myChat", { chatId }, path, {}, row);
  assert.deepEqual(own.items, [{ id: chatId, viewpoint }]);
  await f.denied("teams.myChat", { chatId: await ownChat(f) });
  await f.denied("teams.myChat", { chatId, userId: "another" });
  await f.badPage("teams.myChat", { chatId }, { ...row, id: "19:other@thread.v2" }, "provider_error");
  const message = { ...extra, ...metadata, chatId: chat, id: post, body: { contentType: "text", content: "Read this" },
    mentions: [{ mentionText: "Design", mentioned: { id: "hidden" } }],
    attachments: [{ name: "example.txt", contentType: "reference", content: "hidden", contentUrl: "hidden" }] };
  const list = "teams.myChatMessages";
  const args = { chatId, limit: 1 };
  const next = "https://graph.microsoft.com/v1.0" + path + "/messages?$top=1&$skiptoken=opaque";
  const page = await f.request(list, args, path + "/messages", { $top: "1" }, { value: [message], "@odata.nextLink": next });
  assert.ok(page.cursor);
  const messageId = reference(page);
  assert.deepEqual(page.items, [{ ...metadata, id: messageId }]);
  await f.request(list, args, path + "/messages", { $top: "1", $skiptoken: "opaque" }, { value: [] }, page.cursor);
  await f.badPage(list, args, { value: [message], "@odata.nextLink": next.replace("/me/", "/") }, "provider_error");
  await f.wrongResponse(list, args, { ...message, chatId: "19:other@thread.v2" });
  const op = "teams.myChatMessage";
  const input = { chatId, messageId };
  const detail = await f.request(op, input, path + "/messages/" + post, {}, message);
  assert.deepEqual(detail.items, [{ id: messageId, text: "Read this", mentions: [{ mentionText: "Design" }],
    attachments: [{ name: "example.txt", contentType: "reference" }], createdDateTime: metadata.createdDateTime,
    lastModifiedDateTime: metadata.lastModifiedDateTime }]);
  await f.denied(op, { ...input, chatId: reference(views, 1) });
  await f.denied("teams.chatMessage", { chatId: await ownChat(f), messageId });
  for (const id of [list, "teams.chatViews", op]) {
    await f.denied(op, input, { ...f.grant, rights: f.grant.rights.filter(r => r.id !== id) });
  }
  for (const change of [{ channelIdentity }, { chatId: "19:other@thread.v2" }, { id: "other" }, { replyToId: post },
    { attachments: [{ name: "file?sig=hidden", contentType: "reference" }] }]) {
    await f.badPage(op, input, { ...message, ...change }, "provider_error");
  }
});

test("team mention tags retain their own membership references and cannot select direct members", async t => {
  const f = fixture(t);
  const tenantId = "42345678-1234-4123-8123-123456789abc";
  const userId = "52345678-1234-4123-8123-123456789abc";
  f.grant.identity = { tid: tenantId, oid: "62345678-1234-4123-8123-123456789abc" };
  const { teamId, otherTeam } = await joinedTeam(f);
  const path = teamPath + "/tags";
  const tag = { ...extra, id: "tag=", teamId: team, displayName: "Design", memberCount: 2 };
  const tags = await f.request("teams.tags", { teamId, limit: 2 }, path, { $top: "2" }, { value: [tag, { ...tag, id: "other" }] });
  const tagId = reference(tags);
  const args = { teamId, tagId };
  assert.deepEqual(tags.items[0], { id: tagId, displayName: "Design", memberCount: 2 });
  await f.wrongResponse("teams.tags", { teamId }, { ...tag, teamId: "other" });
  const check = await f.request("teams.tag", args, path + "/tag%3D", {}, tag);
  assert.deepEqual(check.items, [tags.items[0]]);
  await f.denied("teams.tag", { teamId: otherTeam, tagId });
  await f.badPage("teams.tag", args, { ...tag, id: "other" }, "provider_error");
  const memberPath = path + "/tag%3D/members";
  const selected = { ...extra, id: "member=", displayName: "Someone", tenantId, userId };
  for (const change of [{ tenantId: null }, { userId: null }, { userId: "unknown" }, { tenantId: userId },
    { "@odata.type": "#microsoft.graph.aadUserConversationMember" }, { "@removed": {} }]) {
    await f.badPage("teams.tagMembers", args, { value: [selected, { ...selected, ...change }] }, "provider_error");
  }
  const page = await f.request("teams.tagMembers", args, memberPath, { $top: "5" }, { value: [selected] });
  const memberId = reference(page);
  const memberArgs = { ...args, memberId };
  assert.deepEqual(page.items, [{ id: memberId, displayName: "Someone" }]);
  const result = await f.request("teams.tagMember", memberArgs, memberPath + "/member%3D", {}, selected);
  assert.deepEqual(result.items, page.items);
  await f.denied("teams.tagMember", { ...memberArgs, tagId: reference(tags, 1) });
  await f.denied("teams.tagMember", { ...memberArgs, memberId: "member=" });
  await f.denied("teams.chatMember", { chatId: await ownChat(f), memberId });
  await f.denied("teams.tagMember", memberArgs, { ...f.grant, rights: f.grant.rights.filter(r => r.id !== "teams.tags") });
  for (const change of [{ id: "other" }, { tenantId: null }, { tenantId: userId }, { userId: team }]) {
    await f.badPage("teams.tagMember", memberArgs, { ...selected, ...change }, "provider_error");
  }
});

test("associated teams confer no joined-team handles and personal chat members cannot issue contact references", async t => {
  const f = fixture(t);
  const op = "teams.associatedTeams";
  const path = "/me/teamwork/associatedTeams";
  const association = { ...extra, id: team, displayName: "External & Shared" };
  const list = await f.request(op, {}, path, {}, { value: [association] });
  assert.deepEqual(list.items, [{ displayName: "External & Shared" }]);
  await f.denied("teams.team", { teamId: team });
  await f.denied(op, { limit: 1 });
  await f.denied(op, { userId: team });
  await f.badPage(op, {}, { value: Array(11).fill(association) }, "too_large");
  await f.wrongResponse(op, {}, { ...association, displayName: "https://example.test/private" });
  const view = { id: chat, chatType: "meeting", lastUpdatedDateTime: null, viewpoint: { isHidden: true } };
  const views = await f.request("teams.chatViews", {}, "/me/chats", { $top: "5" }, { value: [view] });
  const chatId = reference(views);
  const args = { chatId };
  const members = "teams.myChatMembers";
  const source = { ...extra, id: "participant", displayName: "A & B", roles: ["guest"] };
  const result = await f.request(members, args, "/me" + chatPath + "/members", {}, { value: [source] });
  assert.deepEqual(result.items, [{ displayName: "A & B", roles: ["guest"] }]);
  await f.denied(members, { chatId: await ownChat(f) });
  await f.denied(members, { ...args, limit: 1 });
  await f.denied(members, args, { ...f.grant, rights: f.grant.rights.filter(r => r.id !== "teams.chatViews") });
  await f.badPage(members, args, { value: Array(11).fill(source) }, "too_large");
  await f.badPage(members, args, { value: [source], "@odata.nextLink":
    "https://graph.microsoft.com/v1.0" + chatPath + "/members?$skiptoken=other" }, "provider_error");
  for (const diff of [{ displayName: "<a>unsafe</a>" }, { roles: ["unexpected"] }]) {
    await f.wrongResponse(members, args, { ...source, ...diff });
  }
});

test("channel access and locale fix identity to the grant and expose only the Boolean or locale", async t => {
  const f = fixture(t);
  const oid = "22345678-1234-4123-8123-123456789abc";
  f.grant.identity = { oid, tid: "32345678-1234-4123-8123-123456789abc" };
  const { teamId, channelId, otherTeam } = await hosted(f);
  const op = "teams.myChannelAccess";
  const input = { teamId, channelId };
  for (const value of [true, false]) {
    const result = await f.request(op, input, channelPath + "/doesUserHaveAccess(userId='" + oid + "')", {}, { ...extra, value });
    assert.deepEqual(result.items, [{ value }]);
  }
  await f.denied(op, { ...input, teamId: otherTeam });
  await f.denied(op, { ...input, channelId: channel });
  for (const key of ["userId", "userPrincipalName", "tenantId", "oid", "tid"]) {
    await f.denied(op, { ...input, [key]: oid });
    await f.denied("teams.myLocale", { [key]: oid });
  }
  for (const id of [op, "teams.joined", "teams.channels"]) {
    await f.denied(op, input, { ...f.grant, rights: f.grant.rights.filter(r => r.id !== id) });
  }
  for (const value of ["true", null, 1, ["hidden"]]) await f.badPage(op, input, { value }, "provider_error");
  const locale = { ...extra, id: "userTeamwork", locale: "es-MX" };
  const own = await f.request("teams.myLocale", {}, "/users/" + oid + "/teamwork", {}, locale);
  assert.deepEqual(own.items, [{ locale: "es-MX" }]);
  await f.badPage("teams.myLocale", {}, { ...locale, id: oid }, "provider_error");
  await f.badPage("teams.myLocale", {}, { ...locale, locale: "https://example.test/private" }, "provider_error");
  await f.denied("teams.myLocale", {}, { ...f.grant, identity: { ...f.grant.identity, oid: "unknown" } });
});

test("Teams direct reads keep new-scope sections and locale separate", () => {
  assert.deepEqual(heldTeamsReads.map(r => r.right.id),
    ["teams.associatedTeams", "teams.myChatMembers", "teams.myChannelAccess", "teams.myLocale"]);
  assert.deepEqual(familyTeamsReads.map(r => r.right.id), [
    "teams.members.select", "teams.member", "teams.participantTeams", "teams.userChat", "teams.userChatMembers",
    "teams.userChatMember", "teams.userMessages", "teams.userMessage", "teams.userHosted", "teams.userHostedItem",
    "teams.participantStatus", "teams.channelTags", "teams.channelTag", "teams.channelTagMembers", "teams.channelTagMember",
    "teams.sections", "teams.section", "teams.sectionItems",
  ]);
  for (const r of [...heldTeamsReads, ...familyTeamsReads]) {
    assert.ok(evidenceReads.includes(r));
    assert.equal(extraReads.includes(r), !["teams.myLocale", "teams.sections", "teams.section", "teams.sectionItems"].includes(r.right.id));
    assert.ok(!existing.includes(r) && !pendingTeamsReads.includes(r));
  }
});

test("only the separate picker can resolve one member under the original joined team", async t => {
  const f = fixture(t);
  const { teamId, otherTeam } = await joinedTeam(f);
  const path = teamPath + "/members";
  const row = { ...extra, ...member, id: "selected=" };
  const list = "teams.members.select";
  const selected = await f.request(list, { teamId }, path, { $select: "id,displayName", $top: "5" }, { value: [row] });
  const memberId = reference(selected);
  assert.deepEqual(selected.items, [{ id: memberId, displayName: row.displayName }]);
  const args = { teamId, memberId };
  const result = await f.request("teams.member", args, path + "/selected%3D", {}, row);
  assert.deepEqual(result.items, [{ id: memberId, ...member }]);
  await f.denied("teams.member", { ...args, teamId: otherTeam });
  await f.denied("teams.member", { ...args, memberId: row.id });
  await f.denied("teams.member", args, { ...f.grant, rights: f.grant.rights.filter(r => r.id !== list) });
  await f.wrongResponse(list, { teamId }, { ...row, displayName: "https://invalid/" });
  for (const change of [{ id: "different" }, { roles: ["https://invalid/"] }, { "@removed": {} }]) {
    await f.badPage("teams.member", args, { ...row, ...change }, "provider_error");
  }
});

async function accountChat(f: Fixture) {
  const oid = "62345678-1234-4123-8123-123456789abc";
  const tid = "42345678-1234-4123-8123-123456789abc";
  f.grant.identity = { oid, tid };
  const details = { chatType: "meeting", createdDateTime: metadata.createdDateTime, lastUpdatedDateTime: metadata.lastModifiedDateTime };
  const row = { ...extra, id: chat, ...details, viewpoint: { isHidden: false } };
  const views = await f.request("teams.chatViews", {}, "/me/chats", { $top: "5" },
    { value: [row, { ...row, id: "19:other@thread.v2" }] });
  return { oid, tid, path: "/users/" + oid + chatPath, chatId: reference(views), other: reference(views, 1), row, details };
}

test("the user chat and roster use only the signed-in identity and a private visibility reference", async t => {
  const f = fixture(t);
  const { oid, tid, path, chatId, other, row, details } = await accountChat(f);
  const op = "teams.userChat";
  const info = await f.request(op, { chatId }, path, {}, row);
  assert.deepEqual(info.items, [{ id: chatId, ...details }]);
  await f.denied(op, { chatId, userId: oid });
  await f.denied(op, { chatId: await ownChat(f) });
  await f.denied(op, { chatId }, { ...f.grant, identity: { tid, oid: team } });
  for (const change of [{ id: "19:other@thread.v2" }, { chatType: "https://invalid/" }, { createdDateTime: "invalid" }]) {
    await f.badPage(op, { chatId }, { ...row, ...change }, "provider_error");
  }
  const item = { ...extra, ...member, id: "member=", tenantId: tid, userId: team };
  const list = "teams.userChatMembers";
  const members = await f.request(list, { chatId }, path + "/members", {}, { value: [item] });
  const memberId = reference(members);
  assert.deepEqual(members.items, [{ id: memberId, displayName: member.displayName }]);
  await f.badPage(list, { chatId }, { value: Array(11).fill(item) }, "too_large");
  await f.denied(list, { chatId, limit: 3 });
  const args = { chatId, memberId };
  const check = "teams.userChatMember";
  const detail = await f.request(check, args, path + "/members/member%3D", {}, item);
  assert.deepEqual(detail.items, [{ id: memberId, ...member }]);
  await f.badPage(check, args, { ...item, id: "other" }, "provider_error");
  await f.denied(check, { chatId: other, memberId });
  await f.denied("teams.participantTeams", { userId: memberId });
  await f.denied("teams.chatMember", { chatId: await ownChat(f), memberId });
  await f.denied(check, args, { ...f.grant, rights: f.grant.rights.filter(r => r.id !== list) });
});

test("user message selectors bind continuation, text and protected inline references to caller, chat and message", async t => {
  const f = fixture(t);
  const { oid, path, chatId, other } = await accountChat(f);
  const messages = path + "/messages";
  const row = { ...extra, ...metadata, id: post, chatId: chat,
    body: { contentType: "html", content: '<p>See <at id="0">Anna</at><img src="hidden"><a href="hidden">hidden</a></p>' },
    mentions: [{ mentionText: "Anna", mentioned: { id: "hidden" } }],
    attachments: [{ name: "Notes.txt", contentType: "reference", contentUrl: "https://invalid/", content: "hidden" }] };
  const list = "teams.userMessages";
  const next = "https://graph.microsoft.com/v1.0" + messages + "?$top=2&$skiptoken=opaque";
  const args = { chatId, limit: 2 };
  const page = await f.request(list, args, messages, { $top: "2" },
    { value: [row, { ...row, id: "1620000000001" }], "@odata.nextLink": next });
  assert.ok(page.cursor);
  const messageId = reference(page);
  assert.deepEqual(page.items[0], { ...metadata, id: messageId });
  await f.request(list, args, messages, { $top: "2", $skiptoken: "opaque" }, { value: [] }, page.cursor);
  await f.badPage(list, args, { value: [row], "@odata.nextLink": next.replace(oid, team) }, "provider_error");
  for (const change of [{ chatId: "19:other@thread.v2" }, { channelIdentity }, { messageType: "https://invalid/" }]) {
    await f.wrongResponse(list, args, { ...row, ...change });
  }
  const input = { chatId, messageId };
  const detail = "teams.userMessage";
  const msg = await f.request(detail, input, messages + "/" + post, {}, row);
  assert.deepEqual(msg.items, [{ id: messageId, text: "See Anna", createdDateTime: metadata.createdDateTime,
    lastModifiedDateTime: metadata.lastModifiedDateTime, mentions: [{ mentionText: "Anna" }],
    attachments: [{ name: "Notes.txt", contentType: "reference" }] }]);
  for (const change of [{ channelIdentity }, { id: "wrong" }, { replyToId: post },
    { attachments: [{ name: "https://invalid/", contentType: "reference" }] }]) {
    await f.badPage(detail, input, { ...row, ...change }, "provider_error");
  }
  await f.denied("teams.myChatMessage", input);
  await f.denied(detail, { ...input, chatId: other });
  const inline = "teams.userHosted";
  const location = messages + "/" + post + "/hostedContents";
  const item = { ...extra, id: "hidden=", contentType: null, contentBytes: null };
  const refs = await f.request(inline, input, location, {}, { value: [item] });
  const hostedId = reference(refs);
  assert.deepEqual(refs.items, [{ id: hostedId }]);
  const lookup = "teams.userHostedItem";
  const selection = { ...input, hostedId };
  const checked = await f.request(lookup, selection, location + "/hidden%3D", {}, item);
  assert.deepEqual(checked.items, refs.items);
  for (const change of [{ contentBytes: "raw" }, { contentType: "image/png" }]) {
    await f.wrongResponse(inline, input, { ...item, ...change });
    await f.badPage(lookup, selection, { ...item, ...change }, "provider_error");
  }
  await f.badPage(lookup, selection, { ...item, id: "wrong" }, "provider_error");
  await f.denied(lookup, { ...selection, messageId: reference(page, 1) });
  await f.denied(lookup, { ...selection, hostedId: item.id });
  await f.denied(lookup, { ...selection, chatId: other });
  await f.denied("teams.chatHostedItem", selection);
  for (const id of ["teams.chatViews", list, inline, lookup]) {
    await f.denied(lookup, selection, { ...f.grant, rights: f.grant.rights.filter(r => r.id !== id) });
  }
});

test("channel tag and member references retain the original host, tag, tenant and user", async t => {
  const f = fixture(t);
  const tid = "42345678-1234-4123-8123-123456789abc";
  const oid = "62345678-1234-4123-8123-123456789abc";
  f.grant.identity = { tid, oid };
  const { teamId, channelId, otherTeam, otherChannel } = await hosted(f);
  const parent = { teamId, channelId };
  const tags = "teams.channelTags";
  const path = channelPath + "/tags";
  const row = { ...extra, ...channelIdentity, tagType: "standard", displayName: "Design", memberCount: 3, id: "hidden=" };
  const next = "https://graph.microsoft.com/beta" + path + "?$top=5&$skiptoken=next";
  const page = await f.request(tags, parent, path, { $top: "5" }, {
    value: [row, { ...row, id: "second" }], "@odata.nextLink": next,
  });
  assert.ok(page.cursor);
  await f.request(tags, parent, path, { $top: "5", $skiptoken: "next" }, { value: [] }, page.cursor);
  await f.badPage(tags, parent, { value: [row], "@odata.nextLink": next.replace("beta", "v1.0") }, "provider_error");
  for (const change of [{ teamId: tid }, { channelId: "19:other@thread.tacv2" }, { tagType: "unknown" },
    { displayName: "https://invalid/" }, { memberCount: -1 }]) {
    await f.wrongResponse(tags, parent, { ...row, ...change });
  }
  const tagId = reference(page);
  const args = { ...parent, tagId };
  const result = await f.request("teams.channelTag", args, path + "/hidden%3D", {}, row);
  assert.deepEqual(result.items, [{ id: tagId, displayName: "Design", memberCount: 3 }]);
  await f.badPage("teams.channelTag", args, { ...row, id: "other" }, "provider_error");
  await f.denied("teams.tag", { teamId, tagId });
  for (const change of [{ teamId: otherTeam }, { channelId: otherChannel }, { tagId: row.id }]) {
    await f.denied("teams.channelTag", { ...args, ...change });
  }
  const members = "teams.channelTagMembers";
  const memberPath = path + "/hidden%3D/members";
  const person = { ...extra, id: "participant=", displayName: "Adele", userId: team, tenantId: tid,
    "@odata.type": "#microsoft.graph.teamworkTagMember" };
  const roster = await f.request(members, args, memberPath, { $top: "5" }, { value: [person] });
  const memberId = reference(roster);
  assert.deepEqual(roster.items, [{ id: memberId, displayName: "Adele" }]);
  await f.wrongResponse(members, args, { ...person, tenantId: oid });
  await f.wrongResponse(members, args, { ...person, userId: null });
  const memberArgs = { ...args, memberId };
  const op = "teams.channelTagMember";
  const check = await f.request(op, memberArgs, memberPath + "/participant%3D", {}, person);
  assert.deepEqual(check.items, roster.items);
  await f.denied(op, { ...memberArgs, tagId: reference(page, 1) });
  await f.denied(op, { ...memberArgs, channelId: otherChannel });
  await f.denied("teams.participantTeams", { userId: memberId });
  for (const id of ["teams.joined", "teams.channels", tags, members, op]) {
    await f.denied(op, memberArgs, { ...f.grant, rights: f.grant.rights.filter(r => r.id !== id) });
  }
  for (const change of [{ tenantId: oid }, { userId: oid }, { id: "changed" }, { displayName: "https://invalid/" }]) {
    await f.badPage(op, memberArgs, { ...person, ...change }, "provider_error");
  }
});

test("custom sections exclude system sections before issuing selectors and never grant conversation access", async t => {
  const f = fixture(t);
  const oid = "62345678-1234-4123-8123-123456789abc";
  const tid = "42345678-1234-4123-8123-123456789abc";
  f.grant.identity = { tid, oid };
  const path = "/users/" + oid + "/teamwork/sections";
  const list = "teams.sections";
  const details = { displayName: "Favorites", sortType: "mostRecent", lastModifiedDateTime: metadata.lastModifiedDateTime };
  const section = { ...extra, ...details, id: team, sectionType: "userDefined", items: [{ id: "hidden" }] };
  const system = { ...section, sectionType: "systemDefined", displayName: "hidden", id: tid };
  const page = await f.request(list, {}, path, {}, { value: [system, section], "@microsoft.graph.sectionsOrder": [tid, team] });
  const sectionId = reference(page);
  assert.deepEqual(page.items, [{ id: sectionId, displayName: "Favorites" }]);
  const onlySystem = await f.request(list, {}, path, {}, { value: [system] });
  assert.deepEqual(onlySystem.items, []);
  await f.denied(list, { userId: tid });
  await f.denied(list, { limit: 1 });
  await f.denied(list, {}, { ...f.grant, identity: { tid, oid: "unverified" } });
  for (const change of [{ sectionType: "unknownFutureValue" }, { displayName: "https://invalid/" },
    { displayName: "a".repeat(51) }, { "@odata.type": "#microsoft.graph.chat" }]) {
    await f.wrongResponse(list, {}, { ...section, ...change });
  }
  const args = { sectionId };
  const selected = await f.request("teams.section", args, path + "/" + team, {}, section);
  assert.deepEqual(selected.items, [{ id: sectionId, ...details }]);
  // beta/api/teamworksection-get.md example 1, with each valid custom sort
  // order from beta/resources/teamworksection.md (sectionSortType).
  const example = { "@odata.type": "#microsoft.graph.teamworkSection", id: "a1b2c3d4-e5f6-7890-abcd-ef1234567890",
    displayName: "Favorites", sectionType: "userDefined", isHierarchicalViewEnabled: false,
    createdDateTime: "2025-01-15T10:30:00Z", lastModifiedDateTime: "2025-03-01T14:22:00Z" };
  const picked = { sectionId: reference(await f.request(list, {}, path, {}, { value: [example] })) };
  for (const sortType of ["mostRecent", "unreadThenMostRecent", "userDefinedCustomOrder"]) {
    const item = await f.request("teams.section", picked, path + "/" + example.id, {}, { ...example, sortType });
    assert.deepEqual(item.items, [{ id: picked.sectionId, displayName: example.displayName, sortType,
      lastModifiedDateTime: example.lastModifiedDateTime }]);
  }
  for (const change of [{ sectionType: "systemDefined" }, { id: oid }, { sortType: "nameAlphabetical" },
    { sortType: "unknownFutureValue" }, { sortType: "unexpected" }]) {
    await f.badPage("teams.section", args, { ...section, ...change }, "provider_error");
  }
  const op = "teams.sectionItems";
  const dates = { createdDateTime: metadata.createdDateTime, lastModifiedDateTime: metadata.lastModifiedDateTime };
  const item = { ...extra, ...dates, id: chat, itemType: "chat", displayName: "hidden" };
  const result = await f.request(op, args, path + "/" + team + "/items", {}, { value: [item, { ...item, itemType: "channel", id: channel }] });
  assert.deepEqual(result.items, [{ ...dates, itemType: "chat" }, { ...dates, itemType: "channel" }]);
  await f.denied(op, { sectionId: tid });
  await f.denied(op, args, { ...f.grant, identity: { tid, oid: team } });
  await f.denied(op, args, { ...f.grant, rights: f.grant.rights.filter(r => r.id !== list) });
  await f.denied("teams.userChat", { chatId: sectionId });
  await f.wrongResponse(op, args, { ...item, itemType: "unknownFutureValue" });
  await f.wrongResponse(op, args, { ...item, createdDateTime: "invalid" });
  await f.badPage(op, args, { value: Array(11).fill(item) }, "too_large");
});

test("the beta access roster binds a direct or indirect member to the same person, organization and hosted channel", async t => {
  const f = fixture(t);
  f.grant.identity = { tid: "42345678-1234-4123-8123-123456789abc", oid: "62345678-1234-4123-8123-123456789abc" };
  const { teamId, channelId, otherChannel, otherTeam } = await hosted(f);
  const parent = { teamId, channelId };
  const item = { ...extra, ...member, id: "opaque==", tenantId: "33333333-1234-4123-8123-123456789abc", userId: team,
    "@odata.type": "#microsoft.graph.aadUserConversationMember",
    "@microsoft.graph.originalSourceMembershipUrl": "https://invalid/hidden" };
  const list = "teams.accessMembers";
  const op = "teams.accessMember";
  assert.deepEqual(channelRosterReads.map(r => r.right.id), [list, op]);
  for (const r of channelRosterReads) assert.ok(evidenceReads.includes(r) && !extraReads.includes(r));
  const path = channelPath + "/allMembers";
  const page = await f.request(list, parent, path, {}, { value: [item, { ...item, id: "second", tenantId: f.grant.identity.tid }] });
  const memberId = reference(page);
  assert.deepEqual(page.items[0], { id: memberId, displayName: member.displayName });
  const args = { ...parent, memberId };
  const detail = await f.request(op, args, path + "/opaque%3D%3D", {}, item);
  assert.deepEqual(detail.items, [{ id: memberId, ...member }]);
  for (const change of [{ userId: f.grant.identity.oid }, { tenantId: f.grant.identity.tid }, { id: "second" },
    { roles: ["https://invalid/"] }, { "@removed": {} }]) {
    await f.badPage(op, args, { ...item, ...change }, "provider_error");
  }
  for (const change of [{ displayName: "https://invalid/" }, { userId: null }, { tenantId: null },
    { "@odata.type": "#microsoft.graph.teamworkTagMember" }]) await f.wrongResponse(list, parent, { ...item, ...change });
  await f.badPage(list, parent, { value: Array(11).fill(item) }, "too_large");
  await f.denied(list, { ...parent, limit: 2 });
  await f.denied(op, { ...args, memberId: item.id });
  await f.denied(op, { ...args, teamId: otherTeam });
  await f.denied(op, { ...args, channelId: otherChannel });
  await f.denied("teams.channelMember", args);
  await f.denied("teams.memberPresence", { userId: memberId });
  for (const id of ["teams.joined", "teams.channels", list, op]) {
    await f.denied(op, args, { ...f.grant, rights: f.grant.rights.filter(r => r.id !== id) });
  }
});

test("participant lookups use the same-tenant account verified at issuance and inherit the original chat deadline", async t => {
  const f = fixture(t);
  const tenantId = "42345678-1234-4123-8123-123456789abc";
  const userId = "52345678-1234-4123-8123-123456789abc";
  const oid = "62345678-1234-4123-8123-123456789abc";
  f.grant.identity = { tid: tenantId, oid };
  const start = Date.now();
  let now = start;
  t.mock.method(Date, "now", () => now);
  const chatId = await ownChat(f);
  const person = { ...member, userId, tenantId, id: "member=", "@odata.type": "#microsoft.graph.aadUserConversationMember" };
  const roster = await f.request("teams.chatMembers", { chatId }, chatPath + "/members", {}, { value: [person] });
  const args = { chatId, memberId: reference(roster) };
  const selected = chatPath + "/members/member%3D";
  for (const change of [{ "@removed": { reason: "deleted" } }, { userId: null }, { tenantId: null },
    { tenantId: oid }, { id: "someoneElse" }]) {
    await f.badPage("teams.chatMember", args, { ...person, ...change }, "provider_error");
  }
  now += 540_000;
  const verified = await f.request("teams.chatMember", args, selected, {}, person);
  const ref = verified.items[0]?.userId;
  assert.ok(typeof ref === "string" && ref.startsWith("ref_"));
  const query = { userId: ref };
  // A later roster with no entries does not refresh, prolong or retarget
  // the original reference. Each subsequent request is one directory GET.
  await f.request("teams.chatMembers", { chatId }, chatPath + "/members", {}, { value: [] });
  const presence = { id: userId, availability: "Busy", activity: "InAMeeting" };
  const targets = [
    ["teams.participantTeams", "/users/" + userId + "/joinedTeams", {
      value: [{ tenantId, displayName: "Team", isArchived: false }],
    }],
    ["teams.memberPresence", "/users/" + userId + "/presence", presence],
    ["teams.participantStatus", "/communications/presences/" + userId, presence],
  ] as const;
  for (const [op, path, result] of targets) {
    await f.request(op, query, path, {}, result);
    for (const identity of [{ tid: tenantId, oid: team }, { tid: team, oid }]) {
      await f.denied(op, query, { ...f.grant, identity });
    }
    await f.denied(op, query, { ...f.grant, lineage: "other" });
    await f.denied(op, query, { ...f.grant, revision: 2 });
    await f.denied(op, { ...query, chatId });
    for (const id of ["teams.chats", "teams.chatMembers", "teams.chatMember", op]) {
      for (const change of [{ scopes: ["User.Read"] }, { limits: "changed" }, { revision: "changed" }]) {
        await f.denied(op, query, { ...f.grant, rights: f.grant.rights.map(r => r.id === id ? { ...r, ...change } : r) });
      }
    }
  }
  now = start + 600_000;
  for (const [op] of targets) await f.denied(op, query);
});

const schedulePath = teamPath + "/schedule";
const account = { oid: "62345678-1234-4123-8123-123456789abc", tid: "42345678-1234-4123-8123-123456789abc" };
const startDateTime = "2025-01-08T15:44:09.545Z";
const endDateTime = "2025-01-08T20:45:25.048Z";
const period = { startDateTime, endDateTime };
const shift = { ...period, displayName: "Evening" };
const card = { state: "clockedOut", clockInEvent: { dateTime: startDateTime } };
const clockOutEvent = { dateTime: endDateTime };
const lastModifiedDateTime = endDateTime;
const sent = { state: "pending", senderDateTime: startDateTime };
const dayNote = { contentType: "text", content: "Team briefing at 9" };

test("Shifts stays held with fixed projections, direct joined-team authority and read-only scopes", () => {
  assert.equal(scheduleReads.length, 21);
  for (const r of scheduleReads) {
    assert.ok(evidenceReads.includes(r) && !extraReads.includes(r));
    assert.deepEqual(r.right.scopes, ["Schedule.Read.All"]);
    assert.throws(() => r.plan({ teamId: team, ...(r.references?.itemKey && { entryId: "item" }) }), { code: "unavailable" });
  }
  for (const spec of scheduleSpecs()) {
    for (const change of [
      { fields: { ...spec.fields, userId: "string" as const } }, { scope: "Schedule.ReadWrite.All" },
      { consumes: { teamId: { kind: "teams.team", from: ["teams.associatedTeams"] } } },
      { path: spec.path.replace("/teams/", "/groups/") }, { version: "beta" as const },
      { skipSelect: undefined }, { operationId: "other" },
    ]) assert.throws(() => defineRead({ ...spec, ...change }));
  }
});

test("Shifts reads only the time zone and enabled flag of an existing joined team schedule", async t => {
  const f = fixture(t);
  const op = "teams.schedule.settings";
  await f.denied(op, { teamId: (await joinedTeam(f)).teamId });
  f.grant.identity = account;
  const { teamId } = await joinedTeam(f);
  const settings = { enabled: true, timeZone: "America/Chicago" };
  const result = await f.request(op, { teamId }, schedulePath, {}, { ...settings, timeClockSettings: "hidden" });
  assert.deepEqual(result.items, [settings]);
  for (const change of [{ teamId: account.oid }, { timeZone: "https://example.test" }, { timeZone: "not_a_zone" }]) {
    await f.badPage(op, { teamId }, { ...settings, ...change }, "provider_error");
  }
});

test("each Shifts collection issues references only for its own published or caller-bound records", async t => {
  const f = fixture(t);
  f.grant.identity = account;
  const { teamId, otherTeam } = await joinedTeam(f);
  const me = { userId: account.oid };
  const sender = { senderUserId: account.oid };
  const name = { displayName: "Evening" };
  const open = { ...period, openSlotCount: 2 };
  const dayNoteDate = "2025-01-08";
  const cases: readonly [string, string, object, object, object, object][] = [
    ["shifts", "shift", me, { sharedShift: period }, { sharedShift: shift }, { sharedShift: { ...shift, notes: "hidden" } }],
    ["openShifts", "openShift", {}, { sharedOpenShift: open }, { sharedOpenShift: { ...open, displayName: null } }, {}],
    ["timesOff", "timeOff", me, { sharedTimeOff: period }, { lastModifiedDateTime }, { sharedTimeOff: { ...period, timeOffReasonId: "hidden" } }],
    ["dayNotes", "dayNote", {}, { dayNoteDate }, { sharedDayNote: dayNote }, {}],
    ["schedulingGroups", "schedulingGroup", {}, name, { isActive: true }, { userIds: ["hidden"] }],
    ["timeOffReasons", "timeOffReason", {}, name, { isActive: false }, { code: "hidden" }],
    ["timeCards", "timeCard", me, card, { clockOutEvent }, {
      clockOutEvent: { ...clockOutEvent, isAtApprovedLocation: "hidden" }, originalEntry: "hidden",
    }],
    ["openShiftChangeRequests", "openShiftChangeRequest", sender, sent, { lastModifiedDateTime }, {}],
    ["swapShiftsChangeRequests", "swapShiftsChangeRequest", sender, sent, { lastModifiedDateTime }, { recipientUserId: "hidden" }],
    ["timeOffRequests", "timeOffRequest", sender, sent, { lastModifiedDateTime, ...period }, { timeOffReasonId: "hidden" }],
  ];
  for (const [collection, resource, owner, summary, detail, privateFields] of cases) {
    const list = "teams.schedule." + collection;
    const get = "teams.schedule." + resource;
    const path = schedulePath + "/" + collection;
    const id = "hidden_id";
    const row = { ...owner, ...summary, ...detail, ...privateFields, id, "@odata.type": "#microsoft.graph." + resource,
      senderMessage: "hidden", draftShift: "hidden", draftTimeOff: "hidden", draftDayNote: "hidden", draftOpenShift: "hidden" };
    const ownerField = Object.keys(owner)[0];
    const published = Object.keys(row).find(key => key.startsWith("shared"));
    const suppressed = [{ ...row, isStagedForDeletion: true },
      ...(published ? [{ ...row, [published]: null }] : []),
      ...(ownerField ? [{ ...row, [ownerField]: team }] : [])];
    const page = await f.request(list, { teamId }, path, collection === "timeCards" ? { $top: "5" } : {}, {
      value: [...suppressed, row],
    });
    const entryId = reference(page);
    assert.deepEqual(page.items, [{ id: entryId, ...summary }]);
    const args = { teamId, entryId };
    const picked = await f.request(get, args, path + "/" + id, {}, row);
    assert.deepEqual(picked.items, [{ id: entryId, ...summary, ...detail }]);
    await f.denied(get, { ...args, entryId: id });
    await f.denied(get, { ...args, teamId: otherTeam });
    await f.denied(resource === "shift" ? "teams.schedule.openShift" : "teams.schedule.shift", args);
    await f.denied(get, args, { ...f.grant, identity: { ...account, oid: team } });
    for (const required of [list, get, "teams.joined"]) {
      await f.denied(get, args, { ...f.grant, rights: f.grant.rights.filter(r => r.id !== required) });
      await f.denied(get, args, { ...f.grant, rights: f.grant.rights.map(r => r.id === required ? { ...r, scopes: ["Schedule.ReadWrite.All"] } : r) });
    }
    for (const invalid of [...suppressed, { ...row, id: "other" }, { ...row, "@removed": {} },
      { ...row, teamInfo: { teamId: account.oid } }, { ...row, tenantId: account.oid }, { ...row, "@odata.type": "#microsoft.graph.user" }]) {
      await f.badPage(get, args, invalid, "provider_error");
    }
    if (ownerField) {
      await f.wrongResponse(list, { teamId }, { ...row, [ownerField]: undefined });
      await f.wrongResponse(list, { teamId }, { ...row, userInfo: { userId: team } });
    }
  }
});

test("Shifts rejects unsafe text, malformed dates, incorrect ownership and pages above the raw cap", async t => {
  const f = fixture(t);
  f.grant.identity = account;
  const { teamId } = await joinedTeam(f);
  const args = { teamId };
  const notes = "teams.schedule.dayNotes";
  const row = { id: "NOTE_1", dayNoteDate: "2025-01-08", sharedDayNote: dayNote };
  const entryId = reference(await f.request(notes, args, schedulePath + "/dayNotes", {}, { value: [row] }));
  for (const change of [{ contentType: "html" }, { content: "<script>" }, { content: "https://example.test" },
    { content: "access_token=secret" }, { content: "a".repeat(4097) }]) {
    const bad = { ...row, sharedDayNote: { ...dayNote, ...change } };
    const code = change.content && change.content.length > 4096 ? "too_large" : "provider_error";
    await f.badPage(notes, args, { value: [bad] }, code);
    await f.badPage("teams.schedule.dayNote", { ...args, entryId }, bad, code);
  }
  await f.wrongResponse(notes, args, { ...row, dayNoteDate: "2025-02-30" });
  await f.wrongResponse("teams.schedule.shifts", args, { id: "1", userId: account.oid, sharedShift: { ...shift, endDateTime: startDateTime } });
  await f.wrongResponse("teams.schedule.timeOffRequests", args, { id: "1", senderUserId: account.oid, ...sent, state: "unknown" });
  await f.wrongResponse("teams.schedule.schedulingGroups", args, { id: "1", displayName: "https://example.test" });
  await f.denied(notes, { ...args, limit: 20 });
  await f.badPage(notes, args, { value: Array(11).fill({ sharedDayNote: null }) }, "too_large");
  const cards = "teams.schedule.timeCards";
  const path = schedulePath + "/timeCards";
  const next = "https://graph.microsoft.com/v1.0" + path + "?$top=5&$skipToken=next";
  const page = await f.request(cards, args, path, { $top: "5" }, {
    value: [{ userId: team, id: "hidden" }], "@odata.nextLink": next,
  });
  assert.deepEqual(page.items, []);
  assert.ok(page.cursor && !page.complete);
  await f.request(cards, args, path, { $top: "5", $skipToken: "next" }, { value: [] }, page.cursor);
  for (const link of [next.replace(team, account.oid), next.replace("$skipToken", "$skiptoken"), next.replace("top=5", "top=1")]) {
    await f.badPage(cards, args, { value: [], "@odata.nextLink": link }, "provider_error");
  }
});
