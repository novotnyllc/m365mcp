import assert from "node:assert/strict";
import test from "node:test";
import { oid } from "@m365mcp/broker/test/flow.mjs";
import { draftActions } from "@m365mcp/graph/src/changes/mail-actions.ts";
import { evidenceChanges, extraChanges } from "@m365mcp/graph/src/registry.ts";
import { approvedChange } from "../src/approval-registrations.ts";
import { release } from "../src/release-selection.ts";
import { describeChoice } from "../src/consent.ts";
import { setup } from "./effect-fixture.mjs";

const self = "self@example.test";
const sender = "sender@example.test";
const replyTo = "reply@example.test";
const visible = "visible@example.test";
const carbon = "carbon@example.test";
const to = "forward@example.test";
const person = address => ({ emailAddress: { address } });
const text = content => ({ contentType: "Text", content });
const preference = { headers: { "Preference-Applied": 'outlook.body-content-type="text"' } };

async function scenario(t, change) {
  const op = change.right.id;
  const reply = op === "mail.createReplyAll";
  const selection = approvedChange(change);
  const fixture = setup(t, [], [selection]);
  const { f, connect, calls } = fixture;
  const account = await connect(["mail.read", op]);
  const source = {
    id: "SOURCE=", conversationId: "THREAD=", parentFolderId: "INBOX=", changeKey: "v1", isDraft: false,
    internetMessageId: "<source@example.test>", subject: "Update", from: person(sender), sender: person(sender),
    replyTo: [person(replyTo)], toRecipients: [person(self), person(visible)], ccRecipients: [person(carbon)],
    bccRecipients: [], body: text("first <script>\nlast"), hasAttachments: false,
  };
  f.graph = () => Response.json({ value: [{
    id: source.id, conversationId: source.conversationId, subject: source.subject, from: null,
    receivedDateTime: "2026-01-01T00:00:00Z", isRead: false,
  }] });
  const [message] = (await account.read("mail.list")).items;
  const args = { id: message.id, body: "My response", to: reply ? [replyTo, visible] : [to], cc: reply ? [carbon] : [] };
  const body = text("My response\r\n\r\n> first <script>\r\n> last");
  const payload = { message: {
    subject: (reply ? "RE: " : "FW: ") + source.subject, body,
    toRecipients: args.to.map(person), ccRecipients: args.cc.map(person), bccRecipients: [],
  } };
  const saved = { ...payload.message, id: "DRAFT=", parentFolderId: "DRAFTS=", changeKey: "v2", from: person(self),
    sender: person(self), replyTo: [], isDraft: true, hasAttachments: false, conversationId: source.conversationId };
  const state = { receipt: structuredClone(saved), saved, source, identity: { id: oid, mail: self },
    sourceFiles: { value: [] }, draftFiles: { value: [] }, status: 201 };
  const writes = [];
  calls.length = 0;
  f.graph = async req => {
    const url = new URL(req.url);
    if (req.method === "POST") {
      writes.push({ url: req.url, json: await req.json() });
      if (state.lost) throw new Error("Lost receipt");
      return Response.json(state.receipt, { status: state.status });
    }
    switch (url.pathname) {
      case "/v1.0/me": return Response.json(state.identity);
      case "/v1.0/me/mailFolders/drafts": return Response.json({ id: "DRAFTS=" });
      case "/v1.0/me/messages/SOURCE%3D": return Response.json(source, preference);
      case "/v1.0/me/messages/SOURCE%3D/attachments": return Response.json(state.sourceFiles);
      case "/v1.0/me/messages/DRAFT%3D": return Response.json(saved, preference);
      case "/v1.0/me/messages/DRAFT%3D/attachments": return Response.json(state.draftFiles);
      default: throw new Error("Unexpected request");
    }
  };
  return { ...fixture, account, op, args, payload, state, writes, message };
}

for (const change of draftActions) {
  const op = change.right.id;
  const reply = op === "mail.createReplyAll";
  test(op + " saves exactly one approved draft with ordinary read authority and a complete plain-text quote", async t => {
    assert.ok(evidenceChanges.includes(change) && extraChanges.includes(change));
    assert.ok(release.changes.some(c => c.change === change));
    const rights = release.rights.filter(r => r.id === op || r.id === "mail.read");
    assert.equal(release.canPropose({ rights }, op), true);
    assert.equal(release.canPropose({ rights }, "mail.send"), false);
    assert.equal(release.canPropose({ rights }, reply ? "mail.createForward" : "mail.createReplyAll"), false);
    for (const right of rights) assert.equal(release.canPropose({ rights: [right] }, op), false);
    assert.deepEqual(change.requiresRights, ["mail.read"]);
    assert.deepEqual(change.right.scopes, ["Mail.ReadWrite"]);
    assert.throws(() => approvedChange({ ...change }));
    const { account, args, payload, preview, calls, writes, f, restart } = await scenario(t, change);
    const proposal = await account.propose({ op, args });
    assert.doesNotMatch(JSON.stringify(proposal), /SOURCE|sender@|first|THREAD/);
    let page;
    for (const [lang, quote, submit] of [
      ["en", "Full draft including quote", reply ? "Save reply-all draft" : "Save forward draft"],
      ["es", "Borrador completo con el texto citado", reply ? "Guardar borrador de respuesta a todos" : "Guardar borrador de reenvío"],
      ["ja", "引用を含む下書き全文", reply ? "全員への返信の下書きを保存" : "転送の下書きを保存"],
    ]) {
      const details = describeChoice(change.right, lang);
      assert.equal(details.label, change.operation.label[lang]);
      assert.match(details.description, /unsent|sin enviar|未送信/);
      page = await preview(await account.propose({ op, args }, proposal.intentId), {}, lang);
      const html = await page.clone().text();
      for (const field of [quote, submit, "My response", "first &lt;script&gt;", "last", self, sender, replyTo, visible, carbon, ...args.to]) {
        assert.ok(html.includes(field), field);
      }
      assert.doesNotMatch(html, /<script>|SOURCE=|THREAD=|INBOX=|source@example|ref_[\w-]{22}/);
      assert.equal(writes.length, 0);
    }
    assert.match(await (await f.consent(page)).text(), /Completed/);
    restart();
    assert.equal((await account.propose({ op, args }, proposal.intentId)).status, "Completed");
    assert.deepEqual(writes, [{ url: "https://graph.microsoft.com/v1.0/me/messages/SOURCE%3D/" + op.slice(5), json: payload }]);
    for (const call of calls.filter(c => c.method === "GET")) {
      const url = new URL(call.url);
      if (url.pathname === "/v1.0/me") assert.deepEqual(Object.fromEntries(url.searchParams), { $select: "id,mail" });
      if (url.pathname.endsWith("/attachments")) assert.deepEqual(Object.fromEntries(url.searchParams), { $select: "id", $top: "1" });
      if (url.pathname.endsWith("%3D")) assert.equal(call.headers.get("Prefer"), 'outlook.body-content-type="text"');
    }
    assert.deepEqual(calls.slice(-3).map(c => new URL(c.url).pathname), [
      "/v1.0/me/messages/DRAFT%3D", "/v1.0/me/messages/DRAFT%3D/attachments", "/v1.0/me/messages/SOURCE%3D",
    ]);
  });

  test(op + " refuses wrong references, implied recipients, stale source, hidden attachments and mismatched identity", async t => {
    const { account, args, preview, calls, writes, f, state, message } = await scenario(t, change);
    for (const patch of [{ id: "SOURCE=" }, { id: message.conversationId }, { to: [] }, { bcc: [self] },
      { to: [to, to] }, { cc: undefined }, { body: " " }, { send: true }]) {
      await assert.rejects(account.propose({ op, args: { ...args, ...patch } }));
    }
    assert.equal(calls.length, 0);
    if (reply) {
      for (const patch of [{ to: [sender, visible] }, { cc: [] }, { to: [replyTo, visible, self] }]) {
        await assert.rejects(account.propose({ op, args: { ...args, ...patch } }));
      }
    } else await assert.rejects(account.propose({ op, args: { ...args, cc: [carbon] } }));
    const original = structuredClone(state.source);
    for (const patch of [{ conversationId: "OTHER=" }, { hasAttachments: true }, { isDraft: true },
      { sender: person(visible) }, { replyTo: [person(self), person(to)] }, { bccRecipients: [person(to)] },
      { body: { contentType: "HTML", content: "<p>Example</p>" } }]) {
      Object.assign(state.source, original, patch);
      await assert.rejects(account.propose({ op, args }));
    }
    Object.assign(state.source, original);
    state.sourceFiles = { value: [{ id: "INLINE" }] };
    await assert.rejects(account.propose({ op, args }));
    state.sourceFiles = { value: [], "@odata.nextLink": "untrusted" };
    await assert.rejects(account.propose({ op, args }));
    state.sourceFiles = { value: [] };
    state.identity.id = "other";
    await assert.rejects(account.propose({ op, args }));
    state.identity.id = oid;
    const proposal = await account.propose({ op, args });
    const page = await preview(proposal);
    state.source.changeKey = "changed";
    await f.consent(page);
    assert.equal(writes.length, 0);
  });

  test(op + " stores Unknown after a partial verification failure and never repeats the write", async t => {
    const { account, args, preview, writes, f, state, restart } = await scenario(t, change);
    const proposal = await account.propose({ op, args });
    const page = await preview(proposal);
    if (reply) state.saved.bccRecipients = [person("unapproved@example.test")];
    else state.draftFiles.value.push({ id: "UNREVIEWED" });
    assert.match(await (await f.consent(page)).text(), /Unknown/);
    restart();
    const result = await account.propose({ op, args }, proposal.intentId);
    assert.equal(result.status, "Unknown");
    assert.equal(result.id, undefined);
    assert.equal(writes.length, 1);
  });
}
