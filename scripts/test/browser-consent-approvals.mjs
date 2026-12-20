import assert from "node:assert/strict";
import { Response } from "miniflare";

const recipient = address => ({ emailAddress: { address } });
const message = {
  to: ["alex@example.test"], cc: ["cc@example.test"], bcc: ["bcc@example.test"],
  subject: "Review <proposal>", body: "First line\n<img src=x> & text\n" + "LongField".repeat(35),
};
const draft = {
  id: "draft", conversationId: "draftThread", "@odata.etag": 'W/"EQA+1=="', changeKey: "initial", isDraft: true, subject: "Original",
  toRecipients: message.to.map(recipient), ccRecipients: message.cc.map(recipient), bccRecipients: message.bcc.map(recipient),
  body: { contentType: "html", content: '<p>Dear Alex</p><img src="cid:sig"><blockquote>Quoted history</blockquote>' },
};
const draftPath = "/v1.0/me/messages/draft";
const sendPath = "/v1.0/me/sendMail";

export function assertMailReferences({ id, conversationId }) {
  for (const value of [id, conversationId]) assert.match(value, /^ref_[\w-]+\.[\w-]+$/);
  assert.notEqual(id, conversationId);
}

export function mailbox() {
  const writes = [];
  const current = structuredClone(draft);
  return {
    writes, current, calls: 0, sendStatus: 202,
    async fetch(request, scopes) {
      this.calls++;
      const { method } = request;
      const { origin, pathname } = new URL(request.url);
      const scope = pathname === sendPath ? "Mail.Send" : "Mail.ReadWrite";
      assert.ok(scopes.includes(origin + "/" + scope));
      if (method === "GET") {
        assert.equal(pathname, draftPath);
        return Response.json(current);
      }
      const body = await request.json();
      writes.push({ method, pathname, body });
      // Miniflare would otherwise frame a null body as chunked, an ambiguous acknowledgment.
      if (pathname === sendPath) return new Response(null, { status: this.sendStatus, headers: { "Content-Length": "0" } });
      assert.equal(pathname, draftPath);
      assert.equal(method, "PATCH");
      assert.equal(request.headers.get("If-Match"), current["@odata.etag"]);
      Object.assign(current, body, { changeKey: crypto.randomUUID(), "@odata.etag": 'W/"' + crypto.randomUUID() + '"' });
      return Response.json(current);
    },
  };
}

async function consequence(page, name, expected) {
  const action = page.getByRole("button", { name, exact: true });
  assert.ok(await action.isVisible());
  const warning = await action.evaluate(button => {
    const element = document.getElementById(button.getAttribute("aria-describedby"));
    return element?.checkVisibility() && element.innerText;
  });
  assert.match(warning, expected);
}

async function fields(page) {
  const labels = await page.locator("dt").allTextContents();
  const values = await page.locator("dd").allTextContents();
  return Object.fromEntries(labels.map((label, index) => [label, values[index]]));
}

export async function approvalChecks({ mail, call, sender, sibling, editor, reader, foreignId, review, evict }) {
  async function input(tokens, op, args) {
    const result = await call(tokens, "microsoft365_discover", { op });
    assert.equal(result.isError, false);
    const example = JSON.parse(result.content[0].text.split("example ")[1]);
    assert.equal(example.op, op);
    return { ...example, args };
  }
  async function execute(tokens, request, denied = false) {
    const result = await call(tokens, "microsoft365_execute", request);
    assert.equal(result.isError, denied);
    if (!denied) return JSON.parse(result.content[0].text);
  }
  async function status(tokens, { intentId }, expected) {
    const receipt = await execute(tokens, { status: intentId });
    assert.equal(receipt.intentId, intentId);
    assert.equal(receipt.status, expected);
    assert.ok(!receipt.approvalUrl);
    return receipt;
  }
  async function verifySend(page) {
    assert.ok(await page.getByRole("heading", { name: "Send new message" }).isVisible());
    const details = await fields(page);
    assert.ok(details.TO === message.to[0] && details.CC === message.cc[0] && details.BCC === message.bcc[0]);
    assert.ok(details.Subject === message.subject && details["Plain text"] === message.body);
    await consequence(page, "Send message now", /Approving sends this message now.*To, Cc and Bcc/);
  }

  const send = await input(sender, "mail.send", message);
  const listed = await execute(editor, await input(editor, "mail.list", { limit: 5 }));
  assert.equal(listed.items.length, 1);
  assertMailReferences(listed.items[0]);
  const { id, conversationId } = listed.items[0];
  const edit = await input(editor, "mail.editDraft", { id, subject: "Revised" });
  for (const wrongId of [draft.id, conversationId, foreignId]) {
    const invalid = await input(editor, "mail.editDraft", { id: wrongId, subject: "Invalid" });
    await execute(editor, invalid, true);
  }
  const read = await input(reader, "mail.search", { query: "invoice" });
  for (const [tokens, rev, forbidden] of [
    [reader, read.rev, [send, edit]], [sender, send.rev, [edit, read]], [editor, edit.rev, [send]],
  ]) {
    for (const request of forbidden) await execute(tokens, { ...request, rev }, true);
  }
  // Draft creation shares Mail.ReadWrite with editing and still requires its own consent.
  await execute(editor, { ...send, rev: edit.rev, op: "mail.createDraft" }, true);
  const proposal = await execute(sender, send);
  assert.equal(proposal.status, "Proposed");
  await execute(sender, { ...send, args: { ...message, to: ["other@example.test"] } }, true);
  await review(proposal, "switch");
  await status(sender, send, "Proposed");
  const reissued = await execute(sender, send);
  assert.match(await review(reissued, "cancel", verifySend), /canceled/i);
  await status(sender, send, "NotSent");
  assert.equal((await execute(sender, send)).status, "NotSent");
  const localized = [
    ["es-ES", "Enviar mensaje ahora", /Para, Cc y Cco/, /Revisión cancelada/, /Aceptado.*La entrega no está confirmada/s],
    ["ja-JP", "今すぐ送信", /宛先、Cc、Bcc/, /確認をキャンセルしました/, /受付済み.*配信は未確認です/s],
  ];
  for (const [locale, name, warning, canceled] of localized) {
    const preview = await input(sender, "mail.send", message);
    const receipt = await review(await execute(sender, preview), "cancel", async page => {
      await consequence(page, name, warning);
      assert.ok(Object.values(await fields(page)).includes(message.body));
    }, locale);
    assert.match(receipt, canceled);
    await status(sender, preview, "NotSent");
  }
  assert.equal(mail.calls, 0);

  const fresh = await input(sender, "mail.send", message);
  const ready = await execute(sender, fresh);
  const accepted = await review(ready, "allow", verifySend);
  assert.match(accepted, /Accepted/);
  assert.ok(accepted.includes("Microsoft accepted the message for sending. Delivery is unconfirmed."));
  await evict();
  await status(sender, fresh, "Accepted");
  await status(sibling, fresh, "Unavailable");
  await status(editor, fresh, "Unavailable");
  assert.equal((await execute(sender, fresh)).status, "Accepted");
  assert.equal(mail.writes.length, 1);
  assert.deepEqual(mail.writes[0], {
    method: "POST", pathname: sendPath,
    body: { message: {
      toRecipients: draft.toRecipients, ccRecipients: draft.ccRecipients, bccRecipients: draft.bccRecipients,
      subject: message.subject, body: { contentType: "Text", content: message.body },
    } },
  });

  const subject = await execute(editor, edit);
  assert.match(await review(subject, "allow", async page => {
    const details = await fields(page);
    await consequence(page, "Update draft", /If-Match.*stale subject changes.*Body and recipient changes remain unverified.*Unsynced saves/);
    assert.equal(details["New subject"], edit.args.subject);
    assert.equal(details["Resulting BCC"], message.bcc[0]);
    assert.match(details["Concurrent edits"], /checks the reviewed version.*unsynced Outlook save/);
  }), /Completed/);
  const updatedDraft = await status(editor, edit, "Completed");
  assert.match(updatedDraft.id, /^ref_[\w-]+\.[\w-]+$/);
  assert.notEqual(updatedDraft.id, id);
  assert.deepEqual(mail.writes[1], { method: "PATCH", pathname: draftPath, body: { subject: edit.args.subject } });

  const body = await input(editor, "mail.editDraft", { id: updatedDraft.id, body: { find: "Dear Alex", replace: "Hi Alex" } });
  const updated = { ...draft.body, content: draft.body.content.replace("Dear Alex", "Hi Alex") };
  assert.match(await review(await execute(editor, body), "allow", async page => {
    const details = await fields(page);
    assert.equal(details["Current html"], draft.body.content);
    assert.equal(details["New html"], updated.content);
  }), /Completed/);
  await status(editor, body, "Completed");
  assert.deepEqual(mail.writes[2], { method: "PATCH", pathname: draftPath, body: { body: updated } });

  const stale = await input(editor, "mail.editDraft", { id, subject: "Must not be applied" });
  const waiting = await execute(editor, stale);
  assert.match(await review(waiting, "allow", async page => {
    assert.equal((await fields(page))["New subject"], stale.args.subject);
    mail.current.changeKey = "externalSave";
    mail.current["@odata.etag"] = 'W/"EQA+3=="';
  }), /Not sent.*fresh review/);
  await status(editor, stale, "NotSent");
  assert.deepEqual(mail.current, { ...draft, subject: edit.args.subject, body: updated, changeKey: "externalSave", "@odata.etag": 'W/"EQA+3=="' });
  assert.equal(mail.writes.length, 3);
  assert.equal(mail.calls, 9); // Three writes and two version checks for each draft proposal.

  for (const [locale, name, warning, , acceptedText] of localized) {
    const request = await input(sender, "mail.send", message);
    const result = await review(await execute(sender, request), "allow",
      page => consequence(page, name, warning), locale);
    assert.match(result, acceptedText);
    await status(sender, request, "Accepted");
  }
  assert.deepEqual(mail.writes.slice(3), localized.map(() => mail.writes[0]));

  // An uncertain write must not be retried. Native validation blocks the next approval, never Cancel.
  mail.sendStatus = 502;
  const uncertain = await input(sender, "mail.send", message);
  const outcome = await review(await execute(sender, uncertain), "allow", verifySend);
  assert.match(outcome, /Unknown/);
  assert.match(outcome, /Outlook.*Never retry/);
  await status(sender, uncertain, "Unknown");
  assert.equal((await execute(sender, uncertain)).status, "Unknown");
  const another = await input(sender, "mail.send", message);
  assert.match(await review(await execute(sender, another), "cancel", async page => {
    const check = page.getByRole("checkbox", { name: /checked the destination/ });
    assert.ok(!await check.isChecked());
    await page.locator('button[value="allow"]').click();
    assert.ok(await check.evaluate(box => box.validity.valueMissing));
  }), /canceled/i);
  await status(sender, another, "NotSent");
  assert.equal(mail.writes.length, 4 + localized.length);
}
