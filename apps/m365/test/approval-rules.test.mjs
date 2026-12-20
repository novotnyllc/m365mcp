import assert from "node:assert/strict";
import { test } from "node:test";
import { changes, disableRule } from "@m365mcp/graph/src/changes/mail.ts";
import { reads } from "@m365mcp/graph/src/reads/mail.ts";
import { approvedChange } from "../src/approval-registrations.ts";
import { setup } from "./effect-fixture.mjs";

test("disabling an Inbox rule requires the exact checked rule and an explicit choice", async t => {
  const producers = ["mail.rules.list", "mail.rules.get"];
  const op = "mail.rules.disable";
  const sibling = changes.find(c => c.operation.op === "mail.categories.create");
  const approval = approvedChange(disableRule);
  assert.equal(approval.scope, "personal");
  assert.throws(() => approvedChange({ ...disableRule }), /Unreviewed/);
  const { f, connect, preview, calls, restart } = setup(t, reads.filter(r => producers.includes(r.right.id)),
    [approval, approvedChange(sibling)]);
  const rule = { id: "R=", displayName: "Receipts <button>", sequence: 3, isEnabled: true, hasError: false, isReadOnly: false };
  f.graph = request => {
    if (request.method !== "GET") throw Error("lost response");
    return Response.json(new URL(request.url).pathname.endsWith("/messageRules") ? { value: [rule] } : rule);
  };
  const account = await connect([...producers, op]);
  const category = await connect([...producers, sibling.right.id]);
  const listed = (await account.read(producers[0], { limit: 5 })).items[0].id;
  const ruleId = (await account.read(producers[1], { ruleId: listed })).items[0].id;
  const args = { ruleId, isEnabled: false };
  const request = { op, args };
  const count = calls.length;
  await assert.rejects(category.propose(request), /unavailable/);
  for (const wrong of [{ ...args, ruleId: listed }, { ...args, ruleId: rule.id }, { ...args, isEnabled: true },
    { ...args, actions: { forwardTo: [] } }, { ...args, displayName: "New" }]) {
    await assert.rejects(account.propose({ op, args: wrong }));
  }
  assert.equal(calls.length, count);
  const name = rule.displayName;
  for (const unreadable of [" ", "Hidden\u202erule"]) {
    rule.displayName = unreadable;
    await assert.rejects(account.propose(request), /unavailable/);
  }
  rule.displayName = name;
  for (const lang of ["es", "ja", "en"]) {
    const proposal = await account.propose(request);
    const page = await preview(proposal, {}, lang);
    const html = await page.clone().text();
    assert.match(html, /Receipts &lt;button&gt;/);
    assert.ok(html.includes(rule.id) && html.includes(approval.submitLabel[lang]));
    assert.match(html, /Activada.*Desactivada|有効.*無効|Enabled.*Disabled/);
    assert.match(html, /alertas o el reenvío|通知、転送|alerts or forwarding/);
    assert.match(html, /acciones anteriores|実行済みの処理|Earlier actions/);
    if (lang === "es") rule.displayName = "New rule";
    if (lang === "ja") rule.isEnabled = false;
    if (lang !== "en") {
      assert.match(await (await f.consent(page)).text(), /Not sent.*Outlook/);
      Object.assign(rule, { displayName: name, isEnabled: true });
    } else {
      assert.ok(calls.every(r => r.method === "GET"));
      assert.match(await (await f.consent(page)).text(), /Unknown.*rule is off in Outlook/);
      restart();
      assert.equal((await account.propose(request, proposal.intentId)).status, "Unknown");
    }
  }
  const changesSent = calls.filter(r => r.method !== "GET");
  assert.equal(changesSent.length, 1);
  assert.equal(changesSent[0].method, "PATCH");
  assert.equal(changesSent[0].url, "https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messageRules/R%3D");
  assert.deepEqual(await changesSent[0].json(), { isEnabled: false });
});
