import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { changes as activeChanges, unreadAfter } from "../../src/changes/teams.ts";
import { evidenceChanges, extraChanges } from "../../src/registry.ts";
import { reads } from "../../src/reads/teams.ts";
import { MailReader, type GraphGrant } from "../../src/transport.ts";

const changes = [...activeChanges, unreadAfter];
const tid = "10000000-0000-4000-a000-000000000000";
const oid = "20000000-0000-4000-a000-000000000000";
const userId = "30000000-0000-4000-a000-000000000000";
const teamId = "40000000-0000-4000-a000-000000000000";
const channelId = "19:design@thread.tacv2";
const chatId = "19:example@thread.v2";
const targetChatId = "19:recipient@thread.v2";
const channelIdentity = { teamId, channelId };
const member = { "@odata.type": "#microsoft.graph.aadUserConversationMember",
  id: "member=", displayName: "A & B", userId, tenantId: tid, roles: [] };
const me = { ...member, id: "self", userId: oid, displayName: "Self" };
const message = {
  id: "100", etag: "123", messageType: "message", createdDateTime: "2026-01-01T00:00:00Z", lastModifiedDateTime: "2026-01-01T00:00:00Z",
  deletedDateTime: null, replyToId: null, body: { contentType: "text", content: "Source message" },
  from: { user: { id: userId, tenantId: tid, userIdentityType: "aadUser", displayName: "A & B" } }, attachments: [], mentions: [],
};
const team = "/teams/" + teamId;
const channel = team + "/channels/" + encodeURIComponent(channelId);
const chat = "/chats/" + encodeURIComponent(chatId);
const destination = "/chats/" + encodeURIComponent(targetChatId);
const posts = channel + "/messages";
const replies = posts + "/100/replies";
const messages = chat + "/messages";
const text = "Review & approve";
const origin = "https://graph.microsoft.com";

function change(action: string) {
  const result = changes.find(c => c.operation.op === "teams." + action);
  assert.ok(result);
  return result;
}

async function fixture(t: TestContext) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const records = new Map<string, string>();
  const reader = new MailReader(() => ({
    async put(_, value) {
      const key = String(records.size + 1).padStart(32, "r");
      records.set(key, value);
      return key;
    },
    async get(_, key) { return records.get(key); },
  }), { exec(q, ...args) { return db.prepare(q).all(...args); } }, reads);
  const grant: GraphGrant = {
    identity: { tid, oid }, clientId: "test", lineage: "test", generation: 1, revision: 1, rev: "test",
    policyVersion: "test", rights: [...reads, ...changes].map(c => c.right),
    recheck() {}, async dispatch(_, prepare) { return prepare("fixture")(); },
  };
  const joined = { id: teamId, displayName: "Studio", isArchived: false };
  const hosted = { id: channelId, displayName: "Design", membershipType: "shared", isArchived: false };
  const a = { id: chatId, chatType: "group", topic: "Working group", createdDateTime: null, lastUpdatedDateTime: null };
  const b = { ...a, id: targetChatId, topic: "Recipients" };
  const chatRow = { ...message, chatId };
  const post = { ...message, channelIdentity };
  const reply = { ...post, id: "101", replyToId: "100" };
  const data = new Map<string, unknown>([
    ["/me/joinedTeams", { value: [joined] }], [team, joined], [team + "/channels", { value: [hosted] }], [channel, hosted],
    ["/chats", { value: [a, b] }], [chat, a], [destination, b],
    [chat + "/members", { value: [me, member] }], [destination + "/members", { value: [me, member] }],
    [channel + "/members", { value: [member] }], [channel + "/members/member%3D", member],
    [chat + "/members/member%3D", member], [messages, { value: [chatRow] }], [messages + "/100", chatRow],
    [posts, { value: [post] }], [posts + "/100", post], [replies, { value: [reply] }], [replies + "/101", reply],
  ]);
  const calls: Request[] = [];
  const writes: Request[] = [];
  let respond: () => Response = () => new Response(null, { status: 204 });
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    calls.push(request);
    const url = new URL(request.url);
    assert.equal(url.origin, origin);
    assert.equal(request.redirect, "manual");
    if (request.method === "POST") {
      writes.push(request);
      return respond();
    }
    assert.equal(request.method, "GET");
    assert.ok(url.pathname.startsWith("/v1.0/"));
    const key = url.pathname.slice(5);
    assert.ok(data.has(key), key);
    return Response.json(data.get(key));
  });
  async function ref(op: string, args: object, index = 0) {
    const page = await reader.read(grant, "teams." + op, args);
    const value = page.items[index]?.id;
    assert.ok(typeof value === "string" && value.startsWith("ref_"));
    return value;
  }
  const joinedId = await ref("joined", {});
  const inChannel = { teamId: joinedId, channelId: await ref("channels", { teamId: joinedId }) };
  const inPost = { ...inChannel, messageId: await ref("posts", inChannel) };
  const inReply = { ...inPost, replyId: await ref("replies", inPost) };
  const inChat = { chatId: await ref("chats", {}) };
  const inMessage = { ...inChat, messageId: await ref("chatMessages", inChat) };
  const channelMember = await ref("channelMembers", inChannel);
  const chatMember = await ref("chatMembers", inChat, 1);
  const recipient = await ref("chats", {}, 1);
  calls.length = 0;
  function plan(action: string, args: object) { return change(action).plan(grant, args, reader); }
  return { calls, writes, grant, plan, data, inChannel, inPost, inReply, inChat, inMessage, channelMember, chatMember,
    recipient, reply, post, hosted, respond(next: () => Response) { respond = next; } };
}

const basic = { body: { contentType: "text", content: text } };
const mention = { body: { contentType: "html", content: 'Review &amp; approve <at id="0">A &amp; B</at>' },
  mentions: [{ id: 0, mentionText: member.displayName, mentioned: { user: {
    id: userId, displayName: member.displayName, userIdentityType: "aadUser",
  } } }] };
const quoteText = "Thanks for the update.";
const quoted = { messageId: message.id, messagePreview: message.body.content, messageSender: message.from };
const attachment = { id: message.id, contentType: "messageReference", content: JSON.stringify(quoted),
  contentUrl: null, thumbnailUrl: null, name: null, teamsAppId: null };
const quoteBody = { contentType: "html", content: '<p></p>\n<attachment id="100"></attachment>\n' + quoteText + '\n<p></p>' };
function created(path: string, withMention = false) {
  const quote = path.endsWith("/replyWithQuote");
  return {
    id: "102", messageType: "message", deletedDateTime: null, lastEditedDateTime: null, subject: null, summary: null,
    chatId: path.startsWith(chat) ? chatId : null, channelIdentity: path.startsWith(chat) ? null : channelIdentity,
    replyToId: path === replies ? message.id : null,
    from: { application: null, device: null, user: { userIdentityType: "aadUser", id: oid, tenantId: tid } },
    body: quote ? quoteBody : withMention ? mention.body : basic.body,
    attachments: quote ? [attachment] : [],
    mentions: withMention ? mention.mentions.map(m => ({ ...m,
      mentioned: { application: null, device: null, conversation: null, user: { ...m.mentioned.user, tenantId: tid } } })) : [],
  };
}

test("each post, quote, reply and direct mention emits one reviewed message to its exact destination", async t => {
  const f = await fixture(t);
  const cases: [string, object, string, object][] = [
    ["postChat", f.inChat, messages, basic], ["postChannel", f.inChannel, posts, basic],
    ["replyChannel", f.inPost, replies, basic],
    ["quoteChat", f.inMessage, messages + "/replyWithQuote", { messageIds: ["100"], replyMessage: { body: { contentType: "text", content: quoteText } } }],
    ["mentionChat", { ...f.inChat, mentionId: f.chatMember }, messages, mention],
    ["mentionChannel", { ...f.inChannel, mentionId: f.channelMember }, posts, mention],
    ["mentionReply", { ...f.inPost, mentionId: f.channelMember }, replies, mention],
  ];
  for (const [action, args, path, body] of cases) {
    const authored = action === "quoteChat" ? quoteText : text;
    const plan = f.plan(action, { ...args, text: authored });
    const approved = await plan.review();
    assert.ok(approved.expiresAt && approved.expiresAt > Date.now() && approved.target);
    assert.ok(approved.fields.some(field => field.label === "New text" && field.value.includes(authored)));
    assert.equal(approved.fields.some(field => field.label === "Mention"), action.startsWith("mention"));
    assert.ok(approved.fields.some(field => field.label === "Destination"));
    assert.deepEqual(await plan.review(), approved);
    f.respond(() => Response.json(created(path, action.startsWith("mention")), { status: 201 }));
    const before = f.writes.length;
    const start = plan.prepare(approved, "fixture");
    const result = start();
    assert.equal(f.writes.length, before + 1);
    assert.deepEqual(await result, { status: "Completed" });
    const request = f.writes[before];
    assert.equal(request?.url, origin + "/v1.0" + path);
    assert.deepEqual(await request.json(), body);
    await assert.rejects(start(), { code: "unavailable" });
    assert.throws(() => plan.prepare(approved, "fixture"));
    assert.equal(f.writes.length, before + 1);
  }
});

test("adding and removing reactions use six distinct rights and a 204 confirms acceptance only", async t => {
  const f = await fixture(t);
  for (const [suffix, args, path] of [
    ["Chat", f.inMessage, messages + "/100"], ["Post", f.inPost, posts + "/100"], ["Reply", f.inReply, replies + "/101"],
  ] as const) {
    for (const remove of [true, false]) {
      const action = (remove ? "unreact" : "react") + suffix;
      const plan = f.plan(action, { ...args, reactionType: "💘" });
      const review = await plan.review();
      assert.ok(review.fields.some(field => field.label === "Message" && field.value.includes("Source message")));
      assert.deepEqual(await plan.prepare(review, "fixture")(), { status: "Accepted" });
      const request = f.writes.at(-1);
      assert.equal(request?.url, origin + "/v1.0" + path + (remove ? "/unsetReaction" : "/setReaction"));
      assert.deepEqual(await request.json(), { reactionType: "💘" });
    }
  }
  assert.equal(f.writes.length, 6);
});

test("forwarding binds the source and destination but 200 cannot prove the message and sender", async t => {
  const f = await fixture(t);
  const args = { targetChatId: f.recipient };
  const destinationLock = (await f.plan("postChat", { chatId: f.recipient, text }).review()).target;
  for (const [action, source, path, id] of [
    ["forwardChat", f.inMessage, messages, "100"], ["forwardPost", f.inPost, posts, "100"],
    ["forwardReply", f.inReply, replies, "101"],
  ] as const) {
    const plan = f.plan(action, { ...source, ...args });
    const approved = await plan.review();
    assert.equal(approved.target, destinationLock);
    assert.ok(approved.fields.some(field => field.label === "Source"));
    assert.ok(approved.fields.some(field => field.label === "Message" && field.value.includes(id)));
    assert.ok(approved.fields.some(field => field.label === "Destination" && field.value.includes("Recipients")));
    assert.ok(approved.fields.some(field => field.label === "Participants" && field.value.includes(userId)));
    f.respond(() => Response.json({ value: [{ targetChatId, forwardedMessageId: "103", error: null }] }));
    const before = f.calls.length;
    const start = plan.prepare(approved, "fixture");
    assert.deepEqual(await start(), { status: "Unknown" });
    await assert.rejects(start(), { code: "unavailable" });
    assert.throws(() => plan.prepare(approved, "fixture"), { code: "unavailable" });
    assert.equal(f.calls.length, before + 1);
    const request = f.writes.at(-1);
    assert.equal(request?.url, origin + "/beta" + path + "/forwardToChat");
    assert.deepEqual(await request.json(), { messageIds: [id], targetChatIds: [targetChatId] });
  }
  assert.equal(f.writes.length, 3);
});

test("raw targets, crossed conversations, extra effects and foreign account references fail before requests", async t => {
  const f = await fixture(t);
  for (const args of [
    { chatId, text }, { ...f.inChat, text, mentionId: f.chatMember }, { ...f.inChat, text: " " },
    { ...f.inChat, text: "hidden\u202eoverride" }, { ...f.inChat, text: "text", body: {} },
  ]) assert.throws(() => f.plan("postChat", args), { code: "invalid_arguments" });
  assert.throws(() => f.plan("reactChat", { ...f.inMessage, reactionType: "like" }), { code: "invalid_arguments" });
  for (const plan of [
    f.plan("quoteChat", { ...f.inMessage, chatId: f.recipient, text: quoteText }),
    f.plan("replyChannel", { ...f.inPost, messageId: f.inMessage.messageId, text }),
    f.plan("mentionChat", { ...f.inChat, mentionId: f.channelMember, text }),
    f.plan("mentionChat", { chatId: f.recipient, mentionId: f.chatMember, text }),
    f.plan("forwardReply", { ...f.inReply, targetChatId: f.inChannel.channelId }),
  ]) await assert.rejects(plan.review(), { code: "invalid_arguments" });
  f.grant.identity = { tid, oid: userId };
  await assert.rejects(f.plan("postChat", { ...f.inChat, text }).review(), { code: "invalid_arguments" });
  assert.equal(f.calls.length, 0);
});

test("all rights must remain valid through the final synchronous start", async t => {
  const f = await fixture(t);
  const args = { ...f.inReply, targetChatId: f.recipient };
  const rights = f.grant.rights;
  for (const id of ["teams.forwardReply", ...change("forwardReply").requiresRights]) {
    f.grant.rights = rights.filter(r => r.id !== id);
    assert.throws(() => f.plan("forwardReply", args), { code: "unavailable" });
    f.grant.rights = rights.map(r => r.id === id ? { ...r, limits: "changed" } : r);
    assert.throws(() => f.plan("forwardReply", args), { code: "unavailable" });
  }
  f.grant.rights = rights;
  const plan = f.plan("forwardReply", args);
  const approved = await plan.review();
  const start = plan.prepare(approved, "fixture");
  f.grant.rights = rights.filter(r => r.id !== "teams.postChat");
  await assert.rejects(start(), { code: "unavailable" });
  assert.equal(f.writes.length, 0);
});

test("fresh review invalidates approval when either audience or source message changes", async t => {
  const f = await fixture(t);
  for (const [key, value] of [
    [destination + "/members", { value: [me] }],
    [posts + "/100", { ...f.post, etag: "124" }],
    [posts + "/100", { ...f.post, subject: "New subject", summary: "New push notification" }],
    [channel, { ...f.hosted, membershipType: "private" }],
    [posts + "/100", { ...f.post, body: { contentType: "text", content: "Edited message" } }],
  ] as const) {
    const plan = f.plan("forwardPost", { ...f.inPost, targetChatId: f.recipient });
    const approved = await plan.review();
    assert.ok(approved.fields.some(field => field.label === "Audience" && field.value.includes("other organizations")));
    const old = f.data.get(key);
    f.data.set(key, value);
    assert.notDeepEqual(await plan.review(), approved);
    assert.throws(() => plan.prepare(approved, "fixture"), { code: "unavailable" });
    f.data.set(key, old);
  }
  assert.equal(f.writes.length, 0);
});

test("a partial chat roster, missing self or mismatched member cannot authorize a destination", async t => {
  const f = await fixture(t);
  const args = { ...f.inChat, mentionId: f.chatMember, text };
  const key = chat + "/members";
  for (const data of [
    { value: [me], "@odata.nextLink": "https://example.invalid/more" },
    { value: [member] }, { value: [me, me, member] }, { value: [me, { ...member, userId: teamId }] },
    { value: [me, { ...member, "@odata.type": "#microsoft.graph.anonymousGuestConversationMember" }] },
    { value: [me, { ...member, tenantId: null }] }, { value: [me, { ...member, displayName: "Changed" }] },
  ]) {
    f.data.set(key, data);
    await assert.rejects(f.plan("mentionChat", args).review(), { code: "unavailable" });
  }
  f.data.set(key, { value: [me, member] });
  await assert.rejects(f.plan("forwardChat", { ...f.inMessage, targetChatId: f.inChat.chatId }).review(), { code: "unavailable" });
  assert.equal(f.writes.length, 0);
});

test("forwarding rejects unavailable channels, misbound replies and unsupported source content", async t => {
  const f = await fixture(t);
  const plan = f.plan("forwardReply", { ...f.inReply, targetChatId: f.recipient });
  for (const diff of [{ id: chatId }, { isArchived: true }, { membershipType: "unknownFutureValue" }]) {
    f.data.set(channel, { ...f.hosted, ...diff });
    await assert.rejects(plan.review(), { code: "unavailable" });
  }
  f.data.set(channel, f.hosted);
  for (const diff of [
    { id: "100" }, { replyToId: null }, { replyToId: "999" }, { channelIdentity: { teamId: userId, channelId } },
    { chatId }, { deletedDateTime: "2026-01-01" }, { attachments: [{}] }, { mentions: [{}] }, { messageType: "event" },
    { body: { contentType: "html", content: "<b>hidden</b>" } },
    { etag: null }, { hostedContents: [{}] }, { onBehalfOf: {} }, { policyViolation: {} },
  ]) {
    f.data.set(replies + "/101", { ...f.reply, ...diff });
    await assert.rejects(plan.review(), { code: "unavailable" });
  }
  assert.equal(f.writes.length, 0);
});

test("lost or ambiguous responses never complete or repeat a forward", async t => {
  const f = await fixture(t);
  const sent = { targetChatId, forwardedMessageId: "103", error: null };
  const responses = [
    () => Response.json({ value: [{ ...sent, targetChatId: chatId }] }),
    () => Response.json({ value: [{ ...sent, error: { code: "failed" } }] }),
    () => Response.json({ value: [sent, sent] }),
    () => Response.json({ value: [{ ...sent, messageId: message.id, from: { user: { id: oid, tenantId: tid } } }] }),
    () => new Response(null, { status: 200 }),
    () => Response.json({ value: [sent] }, { status: 201 }),
    () => new Response(null, { status: 500 }),
    () => { throw new Error("response lost"); },
  ];
  for (const respond of responses) {
    const plan = f.plan("forwardPost", { ...f.inPost, targetChatId: f.recipient });
    const approved = await plan.review();
    f.respond(respond);
    const start = plan.prepare(approved, "fixture");
    assert.deepEqual(await start(), { status: "Unknown" });
    await assert.rejects(start(), { code: "unavailable" });
  }
  assert.equal(f.writes.length, responses.length);
});

test("a successful HTTP status alone cannot confirm a message in another channel", async t => {
  const f = await fixture(t);
  for (const [status, expected] of [[201, "Unknown"], [403, "Rejected"], [404, "Rejected"]] as const) {
    const plan = f.plan("postChannel", { ...f.inChannel, text });
    f.respond(() => Response.json({ id: "102", channelIdentity: { teamId: userId, channelId }, replyToId: null }, { status }));
    const result = await plan.prepare(await plan.review(), "fixture")();
    assert.equal(result.status, expected);
    assert.equal(!!result.conflict, status === 404);
  }
  assert.equal(f.writes.length, 3);
});

test("visibility changes target only the signed-in participant and require fresh viewpoint evidence", async t => {
  const f = await fixture(t);
  for (const [action, isHidden, path] of [["hideChat", false, "/hideForUser"], ["unhideChat", true, "/unhideForUser"]] as const) {
    const right = change(action).right;
    assert.deepEqual(right.scopes, ["Chat.ReadWrite"]);
    assert.throws(() => f.plan(action, { ...f.inChat, user: { id: userId } }), { code: "invalid_arguments" });
    const state = { id: chatId, chatType: "group", topic: "Working group" };
    f.data.set(chat, state);
    const plan = f.plan(action, f.inChat);
    await assert.rejects(plan.review(), { code: "unavailable" });
    f.data.set(chat, { ...state, viewpoint: { isHidden } });
    const review = await plan.review();
    assert.ok(review.fields.some(f => f.label === "Visibility" && f.value === JSON.stringify(isHidden ? "hidden" : "visible")));
    f.data.set(chat, { ...state, viewpoint: { isHidden: !isHidden } });
    await assert.rejects(plan.review(), { code: "unavailable" });
    assert.throws(() => plan.prepare(review, "fixture"), { code: "unavailable" });
    f.data.set(chat, { ...state, viewpoint: { isHidden } });
    assert.deepEqual(await plan.prepare(await plan.review(), "fixture")(), { status: "Accepted" });
    const request = f.writes.at(-1);
    assert.equal(request?.url, origin + "/v1.0" + chat + path);
    assert.deepEqual(await request.json(), { user: { id: oid, tenantId: tid } });
  }
  assert.equal(f.writes.length, 2);
});

async function unknownCreation(f: Awaited<ReturnType<typeof fixture>>, action: string, args: object, row: object) {
  const plan = f.plan(action, args);
  const review = await plan.review();
  f.respond(() => Response.json(row, { status: 201 }));
  const before = f.calls.length;
  const start = plan.prepare(review, "fixture");
  assert.deepEqual(await start(), { status: "Unknown" });
  await assert.rejects(start(), { code: "unavailable" });
  assert.throws(() => plan.prepare(review, "fixture"), { code: "unavailable" });
  assert.equal(f.calls.length, before + 1);
  assert.equal(f.calls[before]?.method, "POST");
}

test("201 cannot confirm an unverified author, body or conversation on any plain post or reply", async t => {
  const f = await fixture(t);
  for (const [action, args, path] of [
    ["postChat", f.inChat, messages], ["postChannel", f.inChannel, posts], ["replyChannel", f.inPost, replies],
  ] as const) {
    const expected = created(path);
    const input = { ...args, text };
    await unknownCreation(f, action, input, { id: "102", chatId: expected.chatId,
      channelIdentity: expected.channelIdentity, replyToId: expected.replyToId });
    for (const diff of [
      { id: undefined }, { body: undefined }, { body: { ...basic.body, content: text + " " } },
      { body: { content: text, contentType: "html" } }, { mentions: undefined }, { mentions: mention.mentions },
      { attachments: undefined }, { attachments: [attachment] }, { from: undefined },
      { from: { user: { ...expected.from.user, id: userId } } },
      ...[undefined, null, "", teamId].map(tenantId => ({ from: { user: { ...expected.from.user, tenantId } } })),
      { from: { ...expected.from, application: { id: userId } } }, { messageType: "systemEventMessage" },
      { deletedDateTime: "2026-01-02T00:00:00Z" }, { subject: "Unexpected" }, { policyViolation: {} },
      { "mentions@odata.nextLink": "https://example.invalid" }, { hostedContents: [{}] },
      { replyToId: "999" }, { replyToId: undefined },
      { chatId: targetChatId }, { channelIdentity: { ...channelIdentity, teamId: userId } },
      { channelIdentity: { ...channelIdentity, channelId: "19:other@thread.tacv2" } },
    ]) await unknownCreation(f, action, input, { ...expected, ...diff });
  }
});

test("201 mentions must match the reviewed HTML and exactly one selected AAD participant", async t => {
  const f = await fixture(t);
  const selected = created(messages, true).mentions[0];
  assert.ok(selected);
  for (const [action, source, mentionId, path] of [
    ["mentionChat", f.inChat, f.chatMember, messages], ["mentionChannel", f.inChannel, f.channelMember, posts],
    ["mentionReply", f.inPost, f.channelMember, replies],
  ] as const) {
    const args = { ...source, mentionId, text };
    const expected = created(path, true);
    for (const diff of [
      { body: basic.body }, { body: { ...mention.body, content: mention.body.content.replace('id="0"', 'id="1"') } },
      { mentions: [] }, { mentions: [selected, selected] }, { mentions: [{ ...selected, id: 1 }] },
      { mentions: [{ ...selected, mentionText: "Different" }] },
      { mentions: [{ ...selected, mentioned: { ...selected.mentioned, conversation: { id: chatId } } }] },
      { mentions: [{ ...selected, mentioned: { ...selected.mentioned, tag: {} } }] },
      ...[undefined, null, teamId].map(tenantId => ({ from: { user: { ...expected.from.user, tenantId } } })),
      ...[{ id: oid }, { tenantId: undefined }, { tenantId: null }, { tenantId: userId },
        { displayName: "Different" }, { userIdentityType: "unknown" }].map(change =>
        ({ mentions: [{ ...selected, mentioned: { user: { ...selected.mentioned.user, ...change } } }] })),
    ]) await unknownCreation(f, action, args, { ...expected, ...diff });
  }
});

test("a quote needs exact wrapper text and a single unambiguous reference to the approved source", async t => {
  const f = await fixture(t);
  const row = created(messages + "/replyWithQuote");
  const args = { ...f.inMessage, text: quoteText };
  for (const diff of [
    { id: message.id }, { chatId: targetChatId }, { replyToId: message.id }, { mentions: mention.mentions },
    ...[undefined, null, teamId].map(tenantId => ({ from: { user: { ...row.from.user, tenantId } } })),
    { body: { contentType: "text", content: quoteText } },
    { body: { ...quoteBody, content: quoteBody.content.replace("100", "999") } },
    { body: { ...quoteBody, content: quoteBody.content.replace(quoteText, "Different reply") } },
    { attachments: [] }, { attachments: [attachment, attachment] },
    ...[{ id: "999" }, { content: "{" }, { contentType: "reference" }, { contentUrl: "https://example.invalid" },
      { content: '{"messageId":"999",' + attachment.content.slice(1) },
      ...[{ messagePreview: "truncated" }, { messageId: "999" }, { messageSender: undefined }, { chatId: targetChatId },
        { messageSender: { user: { ...message.from.user, id: oid } } },
        ...[undefined, null, teamId].map(tenantId => ({ messageSender: { user: { ...message.from.user, tenantId } } })),
      ].map(change => ({ content: JSON.stringify({ ...quoted, ...change }) })),
    ].map(change => ({ attachments: [{ ...attachment, ...change }] })),
  ]) await unknownCreation(f, "quoteChat", args, { ...row, ...diff });
});

test("a quote requires an unambiguous source sender bound to a current participant before approval", async t => {
  const f = await fixture(t);
  const args = { ...f.inMessage, text: quoteText };
  const plan = f.plan("quoteChat", args);
  const prior = await plan.review();
  for (const from of [
    ...[undefined, null, "", false, 123, "unsupported", teamId].map(tenantId => ({ user: { ...message.from.user, tenantId } })),
    { user: { ...message.from.user, id: teamId } },
    { user: { ...message.from.user, userIdentityType: "anonymousGuest" } },
    { ...message.from, application: { id: userId } }, { ...message.from, conversation: { id: chatId } },
  ]) {
    f.data.set(messages + "/100", { ...message, chatId, from });
    await assert.rejects(f.plan("quoteChat", args).review(), { code: "unavailable" });
    await assert.rejects(plan.review(), { code: "unavailable" });
    assert.throws(() => plan.prepare(prior, "fixture"), { code: "unavailable" });
  }
  const tenantId = "00000000-0000-0000-0000-000000000000";
  f.data.set(messages + "/100", { ...message, chatId, from: { user: { ...message.from.user, tenantId } } });
  f.data.set(chat + "/members", { value: [me, { ...member, tenantId }] });
  await assert.rejects(f.plan("quoteChat", args).review(), { code: "unavailable" });
  assert.equal(f.writes.length, 0);
});

test("a quote binds a guest sender's tenant at review and in the returned reference", async t => {
  const f = await fixture(t);
  const tenantId = "50000000-0000-4000-a000-000000000000";
  const from = { user: { ...message.from.user, tenantId } };
  f.data.set(messages + "/100", { ...message, chatId, from });
  f.data.set(chat + "/members", { value: [me, { ...member, tenantId }] });
  const args = { ...f.inMessage, text: quoteText };
  const row = created(messages + "/replyWithQuote");
  await unknownCreation(f, "quoteChat", args, row);
  const plan = f.plan("quoteChat", args);
  const review = await plan.review();
  const source = review.fields.find(field => field.label === "Message");
  assert.ok(source);
  assert.equal(JSON.parse(source.value).authorTenant, tenantId);
  const content = JSON.stringify({ ...quoted, messageSender: from });
  f.respond(() => Response.json({ ...row, attachments: [{ ...attachment, content }] }, { status: 201 }));
  assert.deepEqual(await plan.prepare(review, "fixture")(), { status: "Completed" });
});

test("a shared channel mention checks the member's own tenant separately from the sender's", async t => {
  const f = await fixture(t);
  const tenantId = "50000000-0000-4000-a000-000000000000";
  f.data.set(channel + "/members/member%3D", { ...member, tenantId });
  const args = { ...f.inChannel, mentionId: f.channelMember, text };
  const row = created(posts, true);
  await unknownCreation(f, "mentionChannel", args, row);
  const selected = row.mentions[0];
  assert.ok(selected);
  selected.mentioned.user.tenantId = tenantId;
  f.respond(() => Response.json(row, { status: 201 }));
  const plan = f.plan("mentionChannel", args);
  assert.deepEqual(await plan.prepare(await plan.review(), "fixture")(), { status: "Completed" });
});

test("quote text needing unsupported HTML transformations is refused before review or dispatch", async t => {
  const f = await fixture(t);
  for (const text of ["A & B", "1 < 2", "2 > 1", "&amp;"]) {
    assert.throws(() => f.plan("quoteChat", { ...f.inMessage, text }), { code: "invalid_arguments" });
  }
  assert.equal(f.calls.length, 0);
});

test("only an unambiguous empty 204 proves provider acceptance of a reaction", async t => {
  const f = await fixture(t);
  for (const response of [
    new Response(null, { status: 204, headers: { "Content-Length": "3" } }),
    new Response(null, { status: 204, headers: { "Transfer-Encoding": "chunked" } }),
    new Response(null, { status: 204, headers: { "Content-Range": "bytes 0-10/20" } }),
    Object.defineProperty(new Response(null, { status: 204 }), "url", { value: origin + "/v1.0" + destination }),
    Object.defineProperty(new Response(null, { status: 204 }), "redirected", { value: true }),
    Object.defineProperty(new Response(null, { status: 204 }), "body", { value: new Response("unexpected").body }),
    new Response(null, { status: 202 }),
  ]) {
    const plan = f.plan("reactChat", { ...f.inMessage, reactionType: "👍" });
    f.respond(() => response);
    const start = plan.prepare(await plan.review(), "fixture");
    const before = f.calls.length;
    assert.deepEqual(await start(), { status: "Unknown" });
    await assert.rejects(start(), { code: "unavailable" });
    assert.equal(f.calls.length, before + 1);
  }
});

const marker = "markUnreadAfter";
const prior = "2026-01-02T00:00:00.123Z";
const unreadChat = { id: chatId, chatType: "group", topic: "Working group",
  viewpoint: { isHidden: false, lastMessageReadDateTime: prior } };

test("personal unread marker discloses both exact positions and changes only the verified caller’s marker", async t => {
  const f = await fixture(t);
  assert.ok(evidenceChanges.includes(unreadAfter) && extraChanges.includes(unreadAfter));
  const { guidance, right, operation } = unreadAfter;
  assert.equal(right.id, "teams.markUnreadAfter");
  assert.deepEqual(right.scopes, ["Chat.ReadWrite"]);
  assert.match(guidance.consequence, /Later messages will be marked unread for you/);
  assert.match(guidance.consequence, /read receipts/);
  assert.match(guidance.reconcile, /cannot confirm.*Do not retry/);
  assert.deepEqual(Object.keys(operation.label), ["en", "es", "ja"]);
  f.data.set(chat, unreadChat);
  const plan = f.plan(marker, f.inMessage);
  const review = await plan.review();
  assert.equal(review.title, "Mark messages after this one unread for me");
  assert.deepEqual(review.fields.map(field => [field.label, JSON.parse(field.value)]), [
    ["Chat", { type: "group", topic: "Working group" }], ["Participants", ["Self", "A & B"]],
    ["Current read position (UTC)", prior], ["Mark messages after this time unread (UTC)", message.createdDateTime],
    ["Concurrency", "Your read position can change after the last check. There is no atomic version check."],
  ]);
  assert.doesNotMatch(JSON.stringify(review.fields), /19:|https?:|Source message|0000-4000/);
  assert.deepEqual(f.calls.map(c => [c.method, c.url]), [chat, chat + "/members", messages + "/100"].map(path =>
    ["GET", origin + "/v1.0" + path]));
  const fresh = await plan.review();
  assert.deepEqual(fresh.fields, review.fields);
  assert.deepEqual(await plan.prepare(fresh, "fixture")(), { status: "Accepted" });
  assert.equal(f.writes.length, 1);
  const request = f.writes[0];
  assert.equal(request?.url, origin + "/v1.0" + chat + "/markChatUnreadForUser");
  assert.deepEqual(await request.json(), { user: { id: oid, tenantId: tid }, lastMessageReadDateTime: message.createdDateTime });
  assert.throws(() => plan.prepare(fresh, "fixture"), { code: "unavailable" });
});

test("unread targets require a visible chat, complete self membership and a strictly earlier selected timestamp", async t => {
  const f = await fixture(t);
  for (const extra of [{ user: { id: userId } }, { lastMessageReadDateTime: prior }, { text: "new" }]) {
    assert.throws(() => f.plan(marker, { ...f.inMessage, ...extra }), { code: "invalid_arguments" });
  }
  assert.throws(() => f.plan(marker, f.inChat), { code: "invalid_arguments" });
  await assert.rejects(f.plan(marker, { ...f.inMessage, chatId: f.recipient }).review());
  await assert.rejects(f.plan(marker, { ...f.inMessage, messageId: f.inPost.messageId }).review());
  assert.equal(f.calls.length, 0);
  const plan = f.plan(marker, f.inMessage);
  await assert.rejects(plan.review(), { code: "unavailable" });
  for (const change of [{ isHidden: true }, { lastMessageReadDateTime: null },
    { lastMessageReadDateTime: message.createdDateTime }, { lastMessageReadDateTime: "2025-12-31T12:00:00Z" },
    { lastMessageReadDateTime: "2026-01-02T00:00:00.1234567Z" }]) {
    f.data.set(chat, { ...unreadChat, viewpoint: { ...unreadChat.viewpoint, ...change } });
    await assert.rejects(plan.review(), { code: "unavailable" });
  }
  for (const change of [{ isHiddenForAllMembers: true }, { isHiddenForAllMembers: "false" },
    { topic: "https://invalid/" }, { topic: "token=hidden" }, { id: targetChatId }]) {
    f.data.set(chat, { ...unreadChat, ...change });
    await assert.rejects(plan.review(), { code: "unavailable" });
  }
  f.data.set(chat, unreadChat);
  for (const change of [{ chatId: targetChatId }, { id: "wrong" }, { replyToId: "wrong" },
    { createdDateTime: null }, { createdDateTime: prior }, { createdDateTime: "2025-02-31T00:00:00Z" },
    { deletedDateTime: prior }, { messageType: "systemEventMessage" }, { channelIdentity }, { policyViolation: {} }]) {
    f.data.set(messages + "/100", { ...message, chatId, ...change });
    await assert.rejects(plan.review(), { code: "unavailable" });
  }
  f.data.set(messages + "/100", { ...message, chatId });
  for (const roster of [{ value: [member] }, { value: [{ ...me, tenantId: userId }] },
    { value: [me, member], "@odata.nextLink": "https://invalid/" }, { value: [me, me] }]) {
    f.data.set(chat + "/members", roster);
    await assert.rejects(plan.review(), { code: "unavailable" });
  }
  assert.equal(f.writes.length, 0);
});

test("unread approval binds private roster IDs, positions and rights and never retries an uncertain acknowledgment", async t => {
  const f = await fixture(t);
  f.data.set(chat, unreadChat);
  const plan = f.plan(marker, f.inMessage);
  const old = await plan.review();
  f.data.set(chat + "/members", { value: [me, { ...member, userId: teamId }] });
  const updated = await plan.review();
  assert.deepEqual(updated.fields, old.fields);
  assert.notDeepEqual(updated.preconditions, old.preconditions);
  assert.throws(() => plan.prepare(old, "fixture"), { code: "unavailable" });
  const before = await plan.review();
  f.data.set(chat, { ...unreadChat, viewpoint: { isHidden: false, lastMessageReadDateTime: "2026-01-02T00:00:01Z" } });
  const moved = await plan.review();
  assert.notDeepEqual(before.fields, moved.fields);
  assert.throws(() => plan.prepare(before, "fixture"), { code: "unavailable" });
  const rights = f.grant.rights;
  for (const right of [unreadAfter.right.id, ...unreadAfter.requiresRights]) {
    const candidate = f.plan(marker, f.inMessage);
    const approved = await candidate.review();
    f.grant.rights = rights.filter(r => r.id !== right);
    assert.throws(() => candidate.prepare(approved, "fixture"), { code: "unavailable" });
    f.grant.rights = rights;
    await assert.rejects(candidate.review(), { code: "unavailable" });
  }
  assert.equal(f.writes.length, 0);
  f.respond(() => new Response(null, { status: 204, headers: { "Content-Length": "7" } }));
  const start = plan.prepare(await plan.review(), "fixture");
  assert.deepEqual(await start(), { status: "Unknown" });
  await assert.rejects(start(), { code: "unavailable" });
  assert.equal(f.writes.length, 1);
});

test("unread review is tied to the exact selected instant without adding sender or message content", async t => {
  const f = await fixture(t);
  f.data.set(chat, unreadChat);
  const selector = unreadAfter.preflights.find(read => read.documentation === "chatmessage-get");
  assert.ok(selector);
  assert.deepEqual(JSON.parse(selector.projection), [
    "id", "chatId", "channelIdentity", "replyToId", "messageType", "deletedDateTime", "createdDateTime", "policyViolation", "eventDetail",
  ]);
  const plan = f.plan(marker, f.inMessage);
  const original = await plan.review();
  f.data.set(messages + "/100", { ...message, chatId, createdDateTime: "2026-01-01T00:00:00.001Z" });
  const updated = await plan.review();
  assert.notDeepEqual(updated.fields, original.fields);
  assert.notDeepEqual(updated.preconditions, original.preconditions);
  assert.throws(() => plan.prepare(original, "fixture"), { code: "unavailable" });
  assert.equal(f.writes.length, 0);
  f.respond(() => new Response(null, { status: 200 }));
  const start = plan.prepare(await plan.review(), "fixture");
  assert.deepEqual(await start(), { status: "Unknown" });
  await assert.rejects(start(), { code: "unavailable" });
  assert.equal(f.writes.length, 1);
});
