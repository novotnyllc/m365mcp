import assert from "node:assert/strict";
import test from "node:test";
import { categoryRule, filingChanges, folderCategory, folderFlag } from "@m365mcp/graph/src/changes/mail-filing.ts";
import { reads } from "@m365mcp/graph/src/reads/mail.ts";
import { evidenceChanges, extraChanges } from "@m365mcp/graph/src/registry.ts";
import { approvedChange } from "../src/approval-registrations.ts";
import { release } from "../src/release-selection.ts";
import { setup } from "./effect-fixture.mjs";

const path = "/v1.0/me/mailFolders/F%3D/messages/M%3D";
const inbox = "/v1.0/me/mailFolders/inbox/messageRules";
const tags = "/v1.0/me/outlook/masterCategories";
const ruleBody = { displayName: "Review orders", sequence: 2, isEnabled: false,
  conditions: { subjectContains: ["Order"] }, actions: { assignCategories: ["Orders"], stopProcessingRules: false } };

async function scenario(t, change, remove = false) {
  const op = change.right.id;
  const rule = change === categoryRule;
  const flag = change === folderFlag;
  const selected = [
    ...(!flag ? ["mail.categories.list", "mail.categories.get"] : []),
    ...(rule ? ["mail.rules.list"] : ["mail.folders.targets", "mail.folders.get", "mail.folders.messages", "mail.folders.message"]),
  ];
  const fixture = setup(t, reads.filter(r => selected.includes(r.right.id)), [approvedChange(change)]);
  const { connect, f, calls } = fixture;
  const account = await connect([...selected, op]);
  const folder = { id: "F=", parentFolderId: "ROOT=", displayName: "Inbox", wellKnownName: "inbox",
    isHidden: false, childFolderCount: 0, totalItemCount: 1, unreadItemCount: 1 };
  const other = { ...folder, id: "Z=" };
  const message = { id: "M=", parentFolderId: folder.id, conversationId: "THREAD=", subject: "Paper <quote>",
    receivedDateTime: "2026-01-01T00:00:00Z", from: { emailAddress: { address: "writer@example.test" } },
    isRead: false, isDraft: false, changeKey: "V1", "@odata.etag": 'W/"tag1"',
    categories: remove ? ["Keep", "Orders"] : ["Keep"], flag: { flagStatus: remove ? "flagged" : "notFlagged" } };
  const category = { id: "C=", displayName: "Orders", color: "preset2" };
  const prior = { id: "A=", displayName: "First", sequence: 1, isEnabled: true };
  const state = { message, folder, category, prior, rules: { value: [prior] } };
  const writes = [];
  f.graph = async req => {
    const url = new URL(req.url);
    if (req.method !== "GET") {
      const json = await req.json();
      writes.push({ url: req.url, method: req.method, version: req.headers.get("If-Match"), json });
      if (state.lost) throw new Error("Lost result");
      if (state.status) return new Response(null, { status: state.status });
      state.saved = rule ? { id: "NEW=", hasError: false, isReadOnly: false, ...json } :
        { ...message, ...json, changeKey: "V2", "@odata.etag": 'W/"tag2"' };
      if (rule) state.rules.value.push(state.saved);
      const result = structuredClone(state.saved);
      state.after?.(result, state.saved);
      return Response.json(result, { status: rule ? 201 : 200 });
    }
    switch (url.pathname) {
      case "/beta/me/mailFolders": return Response.json({ value: [folder, other] });
      case "/beta/me/mailFolders/msgfolderroot": return Response.json({ id: "ROOT=" });
      case "/beta/me/mailFolders/F%3D": return Response.json(folder);
      case "/beta/me/mailFolders/Z%3D": return Response.json(other);
      case "/beta/me/mailFolders/F%3D/messages": return Response.json({ value: [message] });
      case path: return Response.json(state.saved ?? message, { headers: state.headers });
      case tags: return Response.json({ value: [category] });
      case tags + "/C%3D": return Response.json(category);
      case inbox: return Response.json(state.rules);
      case inbox + "/NEW%3D": return Response.json(state.saved);
      default: throw new Error("Unexpected request");
    }
  };
  const args = {};
  const wrong = [];
  if (!rule) {
    const [first, second] = (await account.read("mail.folders.targets")).items;
    const readFolder = async row => (await account.read("mail.folders.get", { folderId: row.id })).items[0].id;
    const folderId = await readFolder(first);
    const listed = (await account.read("mail.folders.messages", { folderId })).items[0].id;
    const messageId = (await account.read("mail.folders.message", { folderId, messageId: listed })).items[0].id;
    Object.assign(args, { folderId, messageId });
    wrong.push({ folderId: "F=" }, { messageId: listed }, { folderId: await readFolder(second) }, { messageId: "M=" });
  }
  if (!flag) {
    const listed = (await account.read("mail.categories.list")).items[0].id;
    args.categoryId = (await account.read("mail.categories.get", { categoryId: listed })).items[0].id;
    wrong.push({ categoryId: "C=" }, { categoryId: listed });
  }
  Object.assign(args, rule ? { displayName: ruleBody.displayName, subjectContains: "Order" } :
    flag ? { flagStatus: remove ? "notFlagged" : "flagged" } : { action: remove ? "remove" : "add" });
  calls.length = 0;
  return { ...fixture, account, state, writes, op, args, wrong };
}

for (const change of filingChanges) {
  const op = change.right.id;
  const rule = change === categoryRule;
  const flag = change === folderFlag;
  const labels = rule ? ["If later enabled", "Si se activa", "後で Outlook で有効"] :
    flag ? ["Change flag", "Cambiar marca", "フラグを変更"] : ["Change category", "Cambiar categoría", "分類項目を変更"];
  for (const remove of rule ? [false] : [false, true]) {
    test(op + (remove ? " removes" : " adds") + " only the selected metadata after localized review", async t => {
      assert.ok(evidenceChanges.includes(change) && extraChanges.includes(change));
      assert.ok(release.changes.some(c => c.change === change));
      assert.throws(() => approvedChange({ ...change }));
      assert.deepEqual(change.right.scopes, [rule ? "MailboxSettings.ReadWrite" : "Mail.ReadWrite"]);
      assert.deepEqual(change.right.requiresRights, rule ? ["mail.rules.list"] : undefined);
      const { account, args, calls, preview, f, restart, writes } = await scenario(t, change, remove);
      const intent = await account.propose({ op, args });
      assert.doesNotMatch(JSON.stringify(intent), /THREAD=|writer@|tag1|Paper|Orders/);
      let page;
      for (const [i, language] of ["en", "es", "ja"].entries()) {
        page = await preview(await account.propose({ op, args }, intent.intentId), {}, language);
        const html = await page.clone().text();
        for (const text of [labels[i], ...(rule ? ["Order", "Review orders"] : ["Inbox", "writer@example.test", "Paper &lt;quote&gt;"]),
          ...(flag ? [] : ["Orders"])]) assert.ok(html.includes(text), text);
        assert.doesNotMatch(html, /THREAD=|tag1|ref_[\w-]{22}|<quote>/);
        assert.equal(writes.length, 0);
      }
      assert.match(await (await f.consent(page)).text(), /Completed/);
      restart();
      const receipt = await account.propose({ op, args }, intent.intentId);
      assert.equal(receipt.status, "Completed");
      assert.equal(receipt.id, undefined);
      assert.deepEqual(writes, [{ method: rule ? "POST" : "PATCH", url: "https://graph.microsoft.com" + (rule ? inbox : path),
        version: rule ? null : 'W/"tag1"', json: rule ? ruleBody : flag ? { flag: { flagStatus: args.flagStatus } } :
          { categories: remove ? ["Keep"] : ["Keep", "Orders"] } }]);
      const after = calls.slice(calls.findIndex(req => req.method !== "GET") + 1);
      assert.deepEqual(after.map(req => new URL(req.url).pathname), [
        ...(rule ? [inbox + "/NEW%3D", inbox] : [path]), ...(!flag ? [tags + "/C%3D"] : []),
      ]);
    });
  }
  test(op + " rejects raw, wrong-parent, wrong-issuer and unsafe proposals before dispatch", async t => {
    const { account, args, calls, state, wrong, writes } = await scenario(t, change);
    for (const patch of [...wrong, { send: true }, ...(rule ? [{ isEnabled: true }, { subjectContains: " " },
      { actions: { forwardTo: ["x@example.test"] } }] : flag ? [{ flagStatus: "complete" }] : [{ action: "replace" }])]) {
      await assert.rejects(account.propose({ op, args: { ...args, ...patch } }));
    }
    assert.equal(calls.length, 0);
    if (rule) {
      await assert.rejects(account.propose({ op, args: { ...args, displayName: "first" } }));
      state.prior.sequence = 2;
      await assert.rejects(account.propose({ op, args }));
      state.prior.sequence = 1;
      state.rules["@odata.nextLink"] = "https://example.test/next";
      await assert.rejects(account.propose({ op, args }));
    } else {
      const original = structuredClone(state.message);
      for (const patch of [{ "@odata.etag": null }, { "@odata.etag": "*" }, { parentFolderId: "Z=" }, { isDraft: true },
        ...(flag ? [{ flag: { flagStatus: "notFlagged", dueDateTime: {} } }, { flag: { flagStatus: "complete" } }] :
          [{ categories: ["ORDERS"] }, { categories: ["Keep", "keep"] }])]) {
        Object.assign(state.message, original, patch);
        await assert.rejects(account.propose({ op, args }));
      }
      Object.assign(state.message, original);
      state.headers = { ETag: '"other"' };
      await assert.rejects(account.propose({ op, args }));
    }
    assert.equal(writes.length, 0);
  });
  test(op + " rejects changed review or prerequisites before a write", async t => {
    const { account, args, state, preview, f, writes } = await scenario(t, change);
    const page = await preview(await account.propose({ op, args }));
    if (rule) state.prior.isEnabled = false;
    else if (flag) state.folder.displayName = "Renamed";
    else state.category.displayName = "Changed";
    await f.consent(page);
    assert.equal(writes.length, 0);
  });
}

for (const [change, label, alter] of [
  [folderCategory, "stale conditional", state => { state.status = 412; }],
  [folderFlag, "transient failure", state => { state.status = 503; }],
  [folderCategory, "changed conversation", state => { state.after = result => { result.conversationId = "OTHER="; }; }],
  [folderCategory, "extra category on readback", state => { state.after = (_, saved) => saved.categories.push("Other"); }],
  [folderCategory, "changed name on readback", state => { state.after = () => { state.category.displayName = "New"; }; }],
  [folderFlag, "unchanged version", state => { state.after = result => { result.changeKey = "V1"; }; }],
  [folderFlag, "contradictory ETag", state => { state.after = (_, saved) => { saved["@odata.etag"] = '"other"'; }; }],
  [folderFlag, "saved in wrong folder", state => { state.after = (_, saved) => { saved.parentFolderId = "Z="; }; }],
  [categoryRule, "lost receipt", state => { state.lost = true; }],
  [categoryRule, "null extra action in 201", state => { state.after = result => { result.actions.forwardTo = null; }; }],
  [categoryRule, "null extra predicate on readback", state => { state.after = (_, saved) => { saved.conditions.fromAddresses = null; }; }],
  [categoryRule, "additional forwarding", state => { state.after = result => { result.actions.forwardTo = ["x@example.test"]; }; }],
  [categoryRule, "new exception", state => { state.after = (_, saved) => { saved.exceptions = { subjectContains: ["Order"] }; }; }],
  [categoryRule, "activated after creation", state => { state.after = (_, saved) => { saved.isEnabled = true; }; }],
  [categoryRule, "changed order", state => { state.after = () => { state.prior.sequence = 3; }; }],
]) {
  test(change.right.id + " never retries after " + label, async t => {
    const { account, args, op, state, preview, f, writes, restart } = await scenario(t, change);
    const intent = await account.propose({ op, args });
    const page = await preview(intent);
    alter(state);
    await f.consent(page);
    restart();
    const receipt = await account.propose({ op, args }, intent.intentId);
    assert.equal(receipt.status, state.status === 412 ? "Rejected" : "Unknown");
    assert.equal(receipt.id, undefined);
    assert.match(receipt.guidance, /Outlook/);
    assert.equal(writes.length, 1);
  });
}

test("filing contracts fail closed on missing or obsolete authority, identity and reference inputs", async t => {
  for (const change of filingChanges) {
    const { account: { grant }, args, calls } = await scenario(t, change);
    for (const id of [change.right.id, ...change.requiresRights]) {
      const current = grant.rights.find(r => r.id === id);
      const rest = grant.rights.filter(r => r.id !== id);
      for (const extra of [[], [current, current], [{ ...current, limits: "obsolete" }], [{ ...current, scopes: ["Mail.Send"] }]]) {
        assert.throws(() => change.plan({ ...grant, rights: [...rest, ...extra] }, args));
      }
    }
    assert.throws(() => change.plan({ ...grant, identity: { ...grant.identity, oid: "foreign" } }, args));
    assert.equal(calls.length, 0);
  }
});

test("folder categorization requires the category producer scope independently of Mail.ReadWrite", async t => {
  const { account, f, args, op, calls } = await scenario(t, folderCategory);
  const selected = account.grant.rights.map(r => r.id);
  assert.deepEqual(folderCategory.right.scopes, ["Mail.ReadWrite"]);
  assert.deepEqual(account.grant.rights.find(r => r.id === "mail.categories.get").scopes, ["MailboxSettings.Read"]);
  // Simulate a narrower delegated response. Keep all other required scopes
  // in the second case so only the category issuer is missing.
  for (const scope of ["Mail.ReadWrite", "User.Read Mail.ReadBasic Mail.ReadWrite"]) {
    const page = await f.consent(await f.review(selected));
    f.upstream.fields.scope = scope;
    const rejection = await f.broker.fetch(f.callback(page));
    delete f.upstream.fields.scope;
    const requested = f.upstream.calls.at(-1).get("scope").split(" ")
      .filter(s => s.startsWith(f.options.audience + "/")).map(s => s.slice(f.options.audience.length + 1));
    assert.deepEqual(requested.sort(), ["Mail.ReadBasic", "Mail.ReadWrite", "MailboxSettings.Read", "User.Read"]);
    assert.equal(rejection.status, 503);
    assert.equal(rejection.headers.get("Location"), null);
  }
  assert.equal(f.db.sql.exec("SELECT sum(total) AS count FROM broker_signals WHERE reason='scope'").one().count, 2);
  // Even valid sealed references cannot rescue a substituted issuer scope.
  const { grant } = account;
  grant.rights = grant.rights.map(r => r.id === "mail.categories.get" ? { ...r, scopes: ["Mail.ReadWrite"] } : r);
  await assert.rejects(account.propose({ op, args }));
  assert.equal(calls.length, 0);
});
