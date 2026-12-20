import assert from "node:assert/strict";
import { test } from "node:test";
import { oid, other, tid } from "@m365mcp/broker/test/flow.mjs";
import { release } from "../src/release-selection.ts";
import { changes, unreadAfter } from "@m365mcp/graph/src/changes/teams.ts";
import { reads } from "@m365mcp/graph/src/reads/teams.ts";
import { approvedChange } from "../src/approval-registrations.ts";
import { setup } from "./effect-fixture.mjs";

for (const hide of [true, false]) {
  const op = hide ? "teams.hideChat" : "teams.unhideChat";
  test(op + " changes only the signed-in user's list and rechecks the roster and visibility", async t => {
    const producers = ["teams.chats", "teams.chatMembers"];
    const { f, connect, preview, calls, restart } = setup(t,
      reads.filter(r => producers.includes(r.right.id)), changes.map(approvedChange));
    const account = await connect([...producers, op]);
    const chat = { id: "19:example@thread.v2", topic: "Project <button>", chatType: "group",
      createdDateTime: null, lastUpdatedDateTime: null, viewpoint: { isHidden: !hide } };
    const self = { "@odata.type": "#microsoft.graph.aadUserConversationMember", userId: oid, tenantId: tid, displayName: "Self" };
    const roster = [self];
    f.graph = request => {
      if (request.method === "POST") throw Error("lost response");
      const path = new URL(request.url).pathname;
      if (path.endsWith("/chats")) return Response.json({ value: [chat] });
      if (path.endsWith("/members")) return Response.json({ value: roster });
      return Response.json(chat);
    };
    const { items } = await account.read("teams.chats", { limit: 1 });
    const args = { chatId: items[0].id };
    const request = { op, args };
    const count = calls.length;
    await assert.rejects(account.propose({ op, args: { ...args, user: { id: other } } }));
    await assert.rejects(account.propose({ op: hide ? "teams.unhideChat" : "teams.hideChat", args }), /unavailable/);
    await assert.rejects(account.propose({ op: "teams.postChat", args: { ...args, text: "Hello" } }), /unavailable/);
    assert.equal(calls.length, count);
    for (const [index, lang] of ["es", "ja", "en"].entries()) {
      const proposal = await account.propose(request);
      const page = await preview(proposal, {}, lang);
      const html = await page.clone().text();
      assert.match(html, /Project &lt;button&gt;/);
      assert.match(html, /Self/);
      assert.ok(html.includes(chat.id) && html.includes(oid) && html.includes(tid));
      assert.ok(html.includes("<bdi>" + (hide ? ["Visible", "表示", "Visible"] : ["Oculto", "非表示", "Hidden"])[index] + "</bdi>"));
      assert.ok(html.includes(["tu lista de chats", "自分のチャット一覧", "your chat list"][index]));
      if (hide) assert.match(html, /actividad nueva|新しいアクティビティ|New activity/);
      if (lang === "es") {
        chat.viewpoint.isHidden = hide;
        assert.match(await (await f.consent(page)).text(), /Not sent.*Teams/);
        chat.viewpoint.isHidden = !hide;
      } else if (lang === "ja") {
        roster.push({ ...self, displayName: "Guest", userId: other });
        assert.match(await (await f.consent(page)).text(), /Not sent.*Teams/);
      } else {
        assert.ok(calls.every(r => r.method === "GET"));
        assert.match(await (await f.consent(page)).text(), /Unknown.*chat list/);
        restart();
        assert.equal((await account.propose(request, proposal.intentId)).status, "Unknown");
      }
    }
    const writes = calls.filter(r => r.method !== "GET");
    assert.equal(writes.length, 1);
    assert.equal(writes[0].method, "POST");
    assert.equal(new URL(writes[0].url).pathname,
      "/v1.0/chats/" + encodeURIComponent(chat.id) + (hide ? "/hideForUser" : "/unhideForUser"));
    assert.deepEqual(await writes[0].json(), { user: { id: oid, tenantId: tid } });
  });
}

async function chatActions(t, actions) {
  const producers = ["teams.chats", "teams.chatMembers", "teams.chatMessages"];
  const marker = actions.includes(unreadAfter.right.id);
  const { f, connect, preview, calls, row, restart } = setup(t,
    reads.filter(r => producers.includes(r.right.id)), marker ? release.changes.filter(c => c.change === unreadAfter) : changes.map(approvedChange));
  const account = await connect([...producers, ...(marker ? [] : ["teams.postChat"]), ...actions]);
  const chat = { id: "19:example@thread.v2", topic: "Source", chatType: "group", createdDateTime: null, lastUpdatedDateTime: null };
  const target = { ...chat, id: "19:recipient@thread.v2", topic: "Destination" };
  const self = { "@odata.type": "#microsoft.graph.aadUserConversationMember", userId: oid, tenantId: tid, displayName: "Self" };
  const message = { id: "100", chatId: chat.id, messageType: "message", replyToId: null, deletedDateTime: null, etag: "1",
    createdDateTime: "2026-01-01T00:00:00Z", lastModifiedDateTime: "2026-01-01T00:00:00Z",
    from: { user: { id: oid, tenantId: tid, userIdentityType: "aadUser", displayName: "Self" } },
    body: { contentType: "text", content: "Source message" }, attachments: [], mentions: [] };
  f.graph = request => {
    const path = new URL(request.url).pathname;
    if (request.method === "POST") {
      if (path.endsWith("/setReaction")) return new Response(null, { status: 204 });
      return Response.json({ value: [{ targetChatId: target.id, forwardedMessageId: "103", error: null }] });
    }
    if (path.endsWith("/chats")) return Response.json({ value: [chat, target] });
    if (path.endsWith("/members")) return Response.json({ value: [self] });
    if (path.endsWith("/messages")) return Response.json({ value: [message] });
    if (path.endsWith("/messages/100")) return Response.json(message);
    return Response.json(path.endsWith(encodeURIComponent(target.id)) ? target : chat);
  };
  const { items } = await account.read("teams.chats");
  const chatId = items[0].id;
  const messageId = (await account.read("teams.chatMessages", { chatId })).items[0].id;
  return { f, preview, calls, row, restart, account, chat, chatId, messageId, message, targetChatId: items[1].id };
}

test("Teams refuses unbound quotes before issuing approval and when a reviewed source loses its tenant", async t => {
  const { f, preview, calls, account, chatId, messageId, message } = await chatActions(t, ["teams.quoteChat"]);
  const request = { op: "teams.quoteChat", args: { chatId, messageId, text: "Thanks" } };
  delete message.from.user.tenantId;
  await assert.rejects(account.propose(request), { code: "unavailable" });
  message.from.user.tenantId = tid;
  const proposal = await account.propose(request);
  const page = await preview(proposal);
  assert.match(await page.clone().text(), /authorTenant/);
  delete message.from.user.tenantId;
  assert.match(await (await f.consent(page)).text(), /Not sent/);
  assert.equal((await account.status(proposal.intentId)).status, "NotSent");
  assert.ok(calls.every(r => r.method === "GET"));
});

for (const [lang, warning, recovery, accepted] of [
  ["en", /Microsoft receipt cannot confirm which message.*who sent it.*exact content shown/, /exact text.*under your name in the destination chat/, /Completion is unconfirmed.*your reaction/],
  ["es", /recibo de Microsoft no confirma qué mensaje.*quién.*contenido exacto/, /texto exacto.*a tu nombre en el chat de destino/, /no se ha confirmado.*tu reacción/],
  ["ja", /誰がどのメッセージを転送したか.*正確な内容も確認できません/, /転送先のチャット.*本文がそのまま.*自分の名前/, /完了は確認されていません.*自分のリアクション/],
]) {
  test("Teams " + lang + " distinguishes an accepted reaction from an unresolved forward after restart", async t => {
    const { f, preview, calls, row, restart, account, chatId, messageId, targetChatId } =
      await chatActions(t, ["teams.reactChat", "teams.forwardChat"]);
    const reaction = await account.propose({ op: "teams.reactChat", args: { chatId, messageId, reactionType: "👍" } });
    const approve = async page => (await f.consent(page, [], "allow", { "Accept-Language": lang, Accept: "text/html" })).text();
    const result = await approve(await preview(reaction, {}, lang));
    assert.ok(result.includes('lang="' + lang + '"'));
    assert.match(result, accepted);
    assert.equal(row(reaction.intentId).unresolved, 0);
    const request = { op: "teams.forwardChat", args: { chatId, messageId, targetChatId } };
    const proposal = await account.propose(request);
    const page = await preview(proposal, {}, lang);
    assert.match(await page.clone().text(), warning);
    const response = await approve(page);
    assert.ok(response.includes('lang="' + lang + '"'));
    assert.match(response, recovery);
    assert.equal(row(proposal.intentId).unresolved, 1);
    assert.ok(new URL(calls.at(-1).url).pathname.endsWith("/forwardToChat"));
    restart();
    const count = calls.length;
    const receipt = await account.propose(request, proposal.intentId);
    assert.equal(receipt.status, "Unknown");
    assert.match(receipt.guidance, /under your name.*Do not repeat/);
    assert.equal((await account.status(reaction.intentId)).status, "Accepted");
    assert.equal(calls.length, count);
    const next = await preview(await account.propose(request), {}, lang);
    assert.match(await next.text(), /required name="acknowledgment"/);
    assert.equal(calls.filter(r => r.method === "POST").length, 2);
  });
}

for (const lost of [false, true]) {
  test("Teams read marker rechecks the previous position before one " + (lost ? "uncertain" : "accepted") + " request", async t => {
    const op = unreadAfter.right.id;
    const { f, preview, calls, restart, account, chat, chatId, messageId, message } = await chatActions(t, [op]);
    const request = { op, args: { chatId, messageId } };
    chat.viewpoint = { isHidden: false, lastMessageReadDateTime: "2026-01-02T00:00:00Z" };
    const read = f.graph;
    f.graph = wire => {
      if (wire.method === "GET") return read(wire);
      if (lost) throw Error("lost response");
      return new Response(null, { status: 204 });
    };
    await assert.rejects(account.propose({ op, args: { chatId, messageId, user: { id: other } } }));
    const changed = await preview(await account.propose(request));
    chat.viewpoint.lastMessageReadDateTime = "2026-01-02T00:00:01Z";
    await f.consent(changed);
    const pending = await account.propose(request);
    for (const [language, warning] of [["en", /read receipts/], ["es", /confirmaciones de lectura/], ["ja", /開封確認/]]) {
      const page = await preview(await account.propose(request, pending.intentId), {}, language);
      const html = await page.clone().text();
      assert.match(html, warning);
      assert.match(html, /Source.*Self.*2026-01-02T00:00:01Z.*2026-01-01T00:00:00Z/s);
      assert.doesNotMatch(html, /19:example|ref_|Source message/);
      assert(calls.every(r => r.method === "GET"));
      if (language === "ja") await f.consent(page);
    }
    restart();
    assert.equal((await account.propose(request, pending.intentId)).status, lost ? "Unknown" : "Accepted");
    const writes = calls.filter(r => r.method === "POST");
    assert.equal(writes.length, 1);
    assert.equal(new URL(writes[0].url).pathname, "/v1.0/chats/" + encodeURIComponent(chat.id) + "/markChatUnreadForUser");
    assert.deepEqual(await writes[0].json(), { user: { id: oid, tenantId: tid }, lastMessageReadDateTime: message.createdDateTime });
  });
}
