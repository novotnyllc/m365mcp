import assert from "node:assert/strict";
import { test } from "node:test";
import { oid, other, tid } from "@m365mcp/broker/test/flow.mjs";
import { changes } from "@m365mcp/graph/src/changes/teams.ts";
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
