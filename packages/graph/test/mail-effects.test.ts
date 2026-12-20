import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { editBody } from "../src/draft-body.ts";
import { effectOperations, effectRights, mailEffect } from "../src/mail-effects.ts";
import { MailReader, type GraphGrant } from "../src/transport.ts";

const recipient = (address: string) => ({ emailAddress: { address } });
const message = {
  id: "MSG=", subject: "Hello", changeKey: "V1", isDraft: false, parentFolderId: "inboxId",
  conversationId: "C+/==", from: recipient("from@example.test"), replyTo: [recipient("reply@example.test")],
};
const source = '<html><body><p>Dear Pat</p><img src="cid:logo"><p>Signature</p><blockquote>Previous</blockquote></body></html>';
const draft = {
  ...message, id: "D=", isDraft: true, toRecipients: message.replyTo, ccRecipients: [], bccRecipients: [],
  body: { contentType: "html", content: source }, attachments: [{ name: "PRIVATE" }],
};
const compose = { subject: "Hello", body: "Hi", to: ["reply@example.test"] };
const changed = { ...draft, changeKey: "V2", subject: "New" };
const origin = "https://graph.microsoft.com/v1.0/me/";

function fixture(t: TestContext, ...responses: (Response | Error)[]) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const reader = new MailReader(() => { throw Error("No cursors"); }, {
    exec(query, ...args) { return db.prepare(query).all(...args); },
  });
  const calls: Request[] = [];
  const grant: GraphGrant = {
    rights: effectRights, lineage: "test", identity: { tid: "t", oid: "o" }, rev: "r", revision: 1,
    generation: 1, policyVersion: "p", clientId: "client", recheck() {},
    async dispatch(id, prepare) {
      assert.ok(this.rights.some(right => right.id === id));
      const run = prepare("synthetic");
      this.recheck();
      const before = calls.length;
      const pending = run();
      assert.equal(calls.length, before + 1, "fetch must start before yielding");
      const result = await pending;
      this.recheck();
      return result;
    },
  };
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    calls.push(request);
    const next = responses.shift();
    if (next instanceof Error) throw next;
    if (!next) throw Error("Unexpected request");
    return next;
  });
  function effect(op: string, args: unknown) { return mailEffect(grant, op, args, reader); }
  async function run(op: string, args: unknown) {
    const action = effect(op, args);
    const review = await action.review();
    const result = await grant.dispatch(action.right, bearer => action.prepare(review, bearer));
    return { result, review };
  }
  return { calls, grant, reader, effect, run, db };
}

test("every write requires its own exact grant, even with the same upstream permission", t => {
  const { grant, calls, effect } = fixture(t);
  for (const { op, args, example, effect: kind } of effectOperations) {
    assert.equal(args.additionalProperties, false);
    assert.equal(kind, op === "mail.send" ? "send" : "write");
    grant.rights = effectRights;
    assert.deepEqual(effect(op, example).args, example);
    for (const extra of ["account", "from", "sender", "headers", "url", "saveToSentItems", "attachments", "isDraft"]) {
      assert.throws(() => effect(op, { ...example, [extra]: true }), { message: "invalid_arguments" });
    }
    grant.rights = effectRights.filter(right => right.id !== op);
    assert.throws(() => effect(op, example), { message: "unavailable" });
    for (const change of [{ revision: "2" }, { effect: "read" }, { scopes: [] }]) {
      grant.rights = effectRights.map(right => ({ ...right, ...change }));
      assert.throws(() => effect(op, example), { message: "unavailable" });
    }
  }
  assert.equal(calls.length, 0);
});

test("no arbitrary target, delivery of a draft, ambiguous recipient or unbounded message", t => {
  const { calls, effect } = fixture(t);
  for (const bad of [{ id: "D" }, { to: [] }, { cc: ["Pat <p@example.test>"] }, { bcc: ["a@example.test\nb@example.test"] },
    { subject: "Hi\r\nBcc: a@example.test" }, { body: "\ud800" }, { body: "日".repeat(12000) }]) {
    assert.throws(() => effect("mail.send", { ...compose, ...bad }));
  }
  for (const id of ["", "../sendMail", "a?b", "a%2fb", "\\", "a/b"]) {
    assert.throws(() => effect("mail.move", { id, destinationId: "d" }));
    assert.throws(() => effect("mail.move", { id: "a", destinationId: id }));
  }
  for (const change of [{}, { body: "overwrite" }, { body: { find: "", replace: "b" } },
    { body: { find: "a", replace: "b", html: true } }]) {
    assert.throws(() => effect("mail.editDraft", { id: "D", ...change }));
  }
  assert.throws(() => effect("mail.sendDraft", { id: "D" }));
  assert.equal(calls.length, 0);
});

test("subject-only PATCH checks the draft, never loads or rewrites the body, and consumes preparation once", async t => {
  const { effect, calls } = fixture(t, Response.json(draft), Response.json(changed));
  const input = { id: draft.id, subject: "New" };
  const action = effect("mail.editDraft", input);
  input.subject = "Changed";
  assert.equal(action.lock, draft.id);
  const review = await action.review();
  assert.equal(review.changeKey, "V1");
  assert.match(JSON.stringify(review), /unsynced/);
  assert.doesNotMatch(JSON.stringify(review), /PRIVATE|Signature/);
  assert.equal(calls[0]?.headers.has("Prefer"), false);
  assert.equal(calls[0]?.url, origin + "messages/D%3D?%24select=id%2CchangeKey%2CisDraft%2Csubject%2CtoRecipients%2CccRecipients%2CbccRecipients");
  const start = action.prepare(review, "synthetic");
  assert.throws(() => action.prepare(review, "synthetic"));
  assert.deepEqual(await start(), { status: "Completed", id: "D=" });
  await assert.rejects(start());
  assert.equal(calls.length, 2);
  assert.equal(calls[1]?.method, "PATCH");
  assert.equal(calls[1]?.url, origin + "messages/D%3D");
  assert.equal(calls[1]?.headers.has("If-Match"), false);
  assert.deepEqual(await calls[1]?.json(), { subject: "New" });
});

test("body and recipient edits preserve original markup, inline IDs, quote, signature, subject and attachment fields", async t => {
  const bcc = "copy@example.test";
  const body = { contentType: "html", content: source.replace("Dear Pat", "Hello &lt;Pat&gt; &amp; Co") };
  const { calls, run } = fixture(t, Response.json(draft), Response.json({
    ...draft, changeKey: "V2", body, toRecipients: [], bccRecipients: [recipient(bcc)],
  }));
  const { review, result } = await run("mail.editDraft", {
    id: draft.id, body: { find: "Dear Pat", replace: "Hello <Pat> & Co" }, to: [], bcc: [bcc],
  });
  assert.equal(result.status, "Completed");
  assert.equal(calls[0]?.headers.get("Prefer"), "outlook.allow-unsafe-html");
  assert.deepEqual(await calls[1]?.json(), { body, toRecipients: [], bccRecipients: [recipient(bcc)] });
  assert.equal(review.fields.find(f => f.label === "Resulting BCC")?.value, bcc);
  assert.equal(review.fields.find(f => f.label === "Resulting TO")?.value, "(none)");
  assert.doesNotMatch(JSON.stringify(review), /PRIVATE/);
});

test("text splice is literal and fails closed for ambiguity, HTML markup, hidden text and entities", () => {
  const change = { find: "here", replace: "$& <new>" };
  assert.equal(editBody({ contentType: "text", content: "here\r\n--" }, change).content, "$& <new>\r\n--");
  for (const content of ["none", "here here", '<img alt="here">', "<!--here-->", "<script>here</script>", "<p hidden>here</p>",
    "<style>p{display:none}</style><p>here</p>", "<div style='display:none'>here</div>", "<p>&here;</p>", "<title>here</title>",
    "<template>here</template>", "<div inert>here</div>", "<p>he<b>re</b></p>"]) {
    assert.throws(() => editBody({ contentType: "html", content }, change));
  }
});

test("move verifies folder name and message version and returns the new ID", async t => {
  const { calls, run } = fixture(t, Response.json(message), Response.json({ id: "F=", displayName: "Files" }),
    Response.json({ ...message, id: "MOVED", parentFolderId: "F=" }, { status: 201 }));
  const { result, review } = await run("mail.move", { id: message.id, destinationId: "F=" });
  assert.deepEqual(result, { status: "Completed", id: "MOVED" });
  assert.match(JSON.stringify(review), /Files/);
  assert.equal(calls[1]?.url, origin + "mailFolders/F%3D?%24select=id%2CdisplayName");
  assert.equal(calls[2]?.url, origin + "messages/MSG%3D/move");
  assert.deepEqual(await calls[2]?.json(), { destinationId: "F=" });
});

test("createReply keeps the original conversation, honors replyTo and cannot send", async t => {
  const { calls, run } = fixture(t, Response.json(message), Response.json(draft, { status: 201 }));
  const { result, review } = await run("mail.createReply", { id: message.id, body: "Thanks" });
  assert.deepEqual(result, { status: "Completed", id: draft.id });
  assert.equal(review.fields.find(f => f.label === "TO")?.value, "reply@example.test");
  assert.equal(calls[1]?.url, origin + "messages/MSG%3D/createReply");
  assert.deepEqual(await calls[1]?.json(), { message: { body: { contentType: "Text", content: "Thanks" } } });
});

test("draft creation and send are separate POSTs with fixed JSON and independent rights", async t => {
  const { calls, run, grant } = fixture(t, Response.json(draft, { status: 201 }), new Response(null, { status: 202 }));
  grant.rights = effectRights.filter(r => r.id === "mail.createDraft");
  assert.deepEqual((await run("mail.createDraft", compose)).result, { status: "Completed", id: draft.id });
  grant.rights = effectRights.filter(r => r.id === "mail.send");
  const sent = await run("mail.send", compose);
  assert.equal(sent.review.title, "Send new message");
  assert.deepEqual(sent.result, { status: "Accepted" });
  assert.deepEqual(calls.map(r => r.url), [origin + "messages", origin + "sendMail"]);
  for (const request of calls) {
    assert.equal(request.method, "POST");
    assert.equal(request.redirect, "manual");
    assert.equal(request.headers.get("Authorization"), "Bearer synthetic");
    assert.equal(request.headers.get("Content-Type"), "application/json");
    const message = { subject: "Hello", body: { contentType: "Text", content: "Hi" }, toRecipients: draft.toRecipients };
    assert.deepEqual(await request.json(), request.url.endsWith("sendMail") ? { message } : message);
  }
});
