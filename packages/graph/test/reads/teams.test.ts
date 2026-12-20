import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { reads } from "../../src/reads/teams.ts";
import { MailReader, type GraphGrant, type Page } from "../../src/transport.ts";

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
    assert.equal(url.origin + url.pathname, "https://graph.microsoft.com/v1.0" + path);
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
