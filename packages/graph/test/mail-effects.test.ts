import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { rights } from "../src/mail.ts";
import { issueMail } from "../src/mail-references.ts";
import { referencePattern } from "../src/reference-format.ts";
import { removalRight } from "../src/mail-effect-contracts.ts";
import { editBody } from "../src/draft-body.ts";
import { effectOperations, effectRights, mailEffect, mailTransportRevision } from "../src/mail-effects.ts";
import { MailReader, type CursorStore, type GraphGrant } from "../src/transport.ts";

const recipient = (address: string) => ({ emailAddress: { address } });
const message = {
  id: "MSG=", internetMessageId: "<original@example.test>", subject: "Hello", changeKey: "V1", isDraft: false, parentFolderId: "inboxId",
  sender: recipient("sender@example.test"), hasAttachments: true,
  toRecipients: [recipient("a@example.test")], ccRecipients: [recipient("b@example.test")], bccRecipients: [],
  conversationId: "C+/==", from: recipient("from@example.test"), replyTo: [recipient("reply@example.test")],
};
const source = '<html><body><p>Dear Pat</p><img src="cid:logo"><p>Signature</p><blockquote>Previous</blockquote></body></html>';
const tag = 'W/"EQAAABY+123/4=="';
const nextTag = 'W/"EQAAABY+123/5=="';
const draft = {
  "@odata.etag": tag,
  ...message, id: "D=", isDraft: true, toRecipients: message.replyTo, ccRecipients: [], bccRecipients: [],
  body: { contentType: "html", content: source }, attachments: [{ name: "PRIVATE" }],
};
const createdDraft = { ...draft, hasAttachments: false, attachments: [] };
const compose = { subject: "Hello", body: "Hi", to: ["reply@example.test"] };
const changed = { ...draft, "@odata.etag": nextTag, changeKey: "V2", subject: "New" };
const origin = "https://graph.microsoft.com/v1.0/me/";

async function fixture(t: TestContext, ...responses: (Response | Error)[]) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const records = new Map<string, string>();
  const store: CursorStore = {
    async get(_, handle) { return records.get(handle); },
    async put(_, value, _expires, recheck) {
      recheck();
      const handle = crypto.randomUUID();
      records.set(handle, value);
      return handle;
    },
  };
  const reader = new MailReader(() => store, {
    exec(query, ...args) { return db.prepare(query).all(...args); },
  });
  const calls: Request[] = [];
  const grant: GraphGrant = {
    rights: [...effectRights, ...rights], lineage: "test", identity: { tid: "t", oid: "o" }, rev: "r", revision: 1,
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
  const src = { ...message };
  const edit = { ...draft };
  const dir = { id: "F" };
  const files = { id: "F=" };
  const expiresAt = Date.now() + 600_000;
  await issueMail(grant, store, "mail.list", [src, edit], expiresAt, grant.recheck);
  await issueMail(grant, store, "mail.folders", [dir, files], expiresAt, grant.recheck);
  const refs = { draft: edit.id, message: src.id, folder: dir.id, files: files.id, thread: src.conversationId };
  function effect(op: string, args: unknown) { return mailEffect(grant, op, args, reader); }
  async function run(op: string, args: unknown) {
    const action = effect(op, args);
    const review = await action.review();
    const result = await grant.dispatch(action.right, bearer => action.prepare(review, bearer));
    if (!result.id) return { result, review };
    assert.match(result.id, referencePattern);
    const proof = await reader.resolveMail(grant, result.id, "message");
    assert.equal(result.referenceExpiresAt, proof.expiresAt);
    return { result: { status: result.status, id: proof.id }, review };
  }
  return { calls, grant, reader, effect, run, refs, store };
}

test("every write requires its own exact grant, even with the same upstream permission", async t => {
  const { grant, calls, effect } = await fixture(t);
  assert.throws(() => mailTransportRevision("mail.read"), { code: "unavailable" });
  for (const { op, args, example, effect: kind } of effectOperations) {
    assert.equal(args.additionalProperties, false);
    assert.equal(kind, op === "mail.send" ? "send" : "write");
    grant.rights = [...effectRights, ...rights];
    assert.deepEqual(effect(op, example).args, example);
    assert.equal(effect(op, example).transportRevision, mailTransportRevision(op));
    for (const extra of ["account", "from", "sender", "headers", "url", "saveToSentItems", "attachments", "isDraft"]) {
      assert.throws(() => effect(op, { ...example, [extra]: true }), { message: "invalid_arguments" });
    }
    grant.rights = effectRights.filter(right => right.id !== op);
    assert.throws(() => effect(op, example), { message: "unavailable" });
    for (const change of [{ revision: "stale" }, { effect: "read" }, { scopes: [] }]) {
      grant.rights = effectRights.map(right => ({ ...right, ...change }));
      assert.throws(() => effect(op, example), { message: "unavailable" });
    }
  }
  assert.equal(calls.length, 0);
});

test("no arbitrary target, delivery of a draft, ambiguous recipient or unbounded message", async t => {
  const { calls, effect } = await fixture(t);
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
  const { refs, effect, calls } = await fixture(t, Response.json(draft), Response.json(changed));
  const input = { id: refs.draft, subject: "New" };
  const action = effect("mail.editDraft", input);
  input.subject = "Changed";
  assert.equal(action.lock, refs.draft);
  const review = await action.review();
  assert.equal(review.changeKey, "V1");
  assert.equal(review.etag, tag);
  assert.match(JSON.stringify(review), /unsynced/);
  assert.doesNotMatch(JSON.stringify(review), /PRIVATE|Signature/);
  assert.equal(calls[0]?.headers.has("Prefer"), false);
  assert.equal(calls[0]?.url, origin + "messages/D%3D?%24select=id%2CchangeKey%2CisDraft%2Csubject%2CtoRecipients%2CccRecipients%2CbccRecipients%2CconversationId");
  const start = action.prepare(review, "synthetic");
  assert.throws(() => action.prepare(review, "synthetic"));
  const completed = await start();
  assert.equal(completed.status, "Completed");
  assert.match(String(completed.id), referencePattern);
  assert.notEqual(completed.id, refs.draft);
  await assert.rejects(start());
  assert.equal(calls.length, 2);
  assert.equal(calls[1]?.method, "PATCH");
  assert.equal(calls[1]?.url, origin + "messages/D%3D");
  assert.equal(calls[1]?.headers.get("If-Match"), tag);
  assert.deepEqual(await calls[1]?.json(), { subject: "New" });
});

test("body and recipient edits preserve original markup, inline IDs, quote, signature, subject and attachment fields", async t => {
  const bcc = "copy@example.test";
  const body = { contentType: "html", content: source.replace("Dear Pat", "Hello &lt;Pat&gt; &amp; Co") };
  const { refs, calls, run } = await fixture(t, Response.json(draft), Response.json({
    ...draft, "@odata.etag": nextTag, changeKey: "V2", body, toRecipients: [], bccRecipients: [recipient(bcc)],
  }));
  const { review, result } = await run("mail.editDraft", {
    id: refs.draft, body: { find: "Dear Pat", replace: "Hello <Pat> & Co" }, to: [], bcc: [bcc],
  });
  assert.equal(result.status, "Completed");
  assert.equal(calls[0]?.headers.get("Prefer"), "outlook.allow-unsafe-html");
  assert.equal(calls[1]?.headers.get("If-Match"), tag);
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
    "<p>here</p><p>&#104;ere</p>", "<p style='color:transparent'>here</p>",
    '<p popover>here</p>', '<font color="white">here</font>', '<body onload="hide()">here</body>',
    '<!--[if mso]><style>p{display:none}</style><![endif]--><p>here</p>',
    "<template>here</template>", "<div inert>here</div>", "<p>he<b>re</b></p>"]) {
    assert.throws(() => editBody({ contentType: "html", content }, change));
  }
});

function filing(id: string, displayName: string, deleted = "D") {
  return [Response.json(message), Response.json({ id: "root" }), Response.json({ id: deleted }),
    Response.json({ id: message.parentFolderId, displayName: "Inbox", parentFolderId: "root" }),
    Response.json({ id, displayName, parentFolderId: "root" })];
}

test("move verifies folder name and message version and returns the new ID", async t => {
  const { refs, calls, run } = await fixture(t, ...filing("F=", "Files"), Response.json({ ...message, id: "MOVED", parentFolderId: "F=" }, { status: 201 }));
  const { result, review } = await run("mail.move", { id: refs.message, destinationId: refs.files });
  assert.deepEqual(result, { status: "Completed", id: "MOVED" });
  assert.match(JSON.stringify(review), /Files/);
  assert.equal(calls[1]?.url, origin + "mailFolders/msgfolderroot?%24select=id");
  assert.equal(calls[3]?.url, origin + "mailFolders/inboxId?%24select=id%2CdisplayName%2CparentFolderId");
  assert.equal(calls[4]?.url, origin + "mailFolders/F%3D?%24select=id%2CdisplayName%2CparentFolderId");
  assert.equal(calls[2]?.url, origin + "mailFolders/deleteditems?%24select=id");
  assert.equal(calls[5]?.url, origin + "messages/MSG%3D/move");
  assert.deepEqual(await calls[5]?.json(), { destinationId: "F=" });
});

test("createReply keeps the original conversation, honors replyTo and cannot send", async t => {
  const { refs, calls, run } = await fixture(t, Response.json(message),
    Response.json({ ...createdDraft, body: { contentType: "text", content: "Thanks" } }, { status: 201 }));
  const { result, review } = await run("mail.createReply", { id: refs.message, body: "Thanks" });
  assert.deepEqual(result, { status: "Completed", id: draft.id });
  const fields = Object.fromEntries(review.fields.map(f => [f.label, f.value]));
  assert.equal(fields["Original sender"], "sender@example.test");
  assert.equal(fields["Original FROM"], "from@example.test");
  assert.equal(fields["Original Reply-To"], "reply@example.test");
  assert.equal(fields["Original TO"], "a@example.test");
  assert.equal(fields["Original CC"], "b@example.test");
  assert.equal(fields["Original BCC"], "(none)");
  assert.equal(fields["Original non-inline attachments"], "Yes");
  assert.match(fields["Reply attachments"] ?? "", /inline content/);
  assert.equal(fields.TO, "reply@example.test");
  assert.equal(fields.CC, "(none)");
  assert.equal(fields.BCC, "(none)");
  assert.equal(new URL(calls[0]?.url ?? "").searchParams.get("$select"),
    "id,changeKey,isDraft,subject,sender,from,replyTo,toRecipients,ccRecipients,bccRecipients,conversationId,hasAttachments");
  assert.equal(calls[1]?.url, origin + "messages/MSG%3D/createReply");
  assert.deepEqual(await calls[1]?.json(), { message: { body: { contentType: "Text", content: "Thanks" } } });
});

test("draft creation and send are separate POSTs with fixed JSON and independent rights", async t => {
  const { calls, run, grant } = await fixture(t, Response.json({
    ...createdDraft, body: { contentType: "Text", content: compose.body },
  }, { status: 201 }), new Response(null, { status: 202 }));
  grant.rights = effectRights.filter(r => r.id === "mail.createDraft");
  assert.deepEqual((await run("mail.createDraft", compose)).result, { status: "Completed", id: draft.id });
  grant.rights = effectRights.filter(r => r.id === "mail.send");
  const sent = await run("mail.send", compose);
  assert.equal(sent.review.title, "Send new message");
  assert.deepEqual(sent.result, { status: "Accepted" });
  assert.deepEqual(calls.map(r => r.url), [origin + "messages", origin + "sendMail"]);
  for (const request of calls) {
    assert.equal(request.method, "POST");
    assert.equal(request.headers.has("If-Match"), false);
    assert.equal(request.redirect, "manual");
    assert.equal(request.headers.get("Authorization"), "Bearer synthetic");
    assert.equal(request.headers.get("Content-Type"), "application/json");
    const message = { subject: "Hello", body: { contentType: "Text", content: "Hi" }, toRecipients: draft.toRecipients };
    assert.deepEqual(await request.json(), request.url.endsWith("sendMail") ? { message } : message);
  }
});

test("stale versions, tampered review fields, sent or unverifiable drafts stop before PATCH", async t => {
  const failures = [
    new Response(null, { status: 404 }), Response.json({ ...draft, isDraft: false }),
    Response.json({ ...draft, id: "another" }), Response.json({ ...draft, changeKey: null }),
    Response.json({ ...draft, bccRecipients: null }), Response.json({ ...draft, "@odata.nextLink": "https://example.test/" }),
    new Response('{"id":"bad","id":"D="}', { headers: { "Content-Type": "application/json" } }),
  ];
  const { refs, calls, effect } = await fixture(t, Response.json(draft), Response.json(changed), Response.json(draft), ...failures);
  const action = effect("mail.editDraft", { id: refs.draft, subject: "New" });
  const stale = await action.review();
  await action.review();
  assert.throws(() => action.prepare(stale, "synthetic"));
  const current = await action.review();
  assert.throws(() => action.prepare({ ...current, fields: [] }, "synthetic"));
  for (const _ of failures) {
    await assert.rejects(action.review(), { message: "provider_error" });
    assert.throws(() => action.prepare(current, "synthetic"));
  }
  assert.equal(calls.length, failures.length + 3);
  assert.ok(calls.every(r => r.method === "GET"));
});

test("a racing external save produces a conflict or unknown outcome without a second dispatch", async t => {
  const rejected = { status: "Rejected", conflict: true };
  const unknown = { status: "Unknown" };
  const cases: [Response | Error, object][] = [
    [new Response(null, { status: 409 }), rejected],
    [new Response(null, { status: 412 }), rejected],
    [new Error("provider details"), unknown],
    [Response.json({ ...changed, "@odata.etag": tag }), unknown],
    [Response.json({ ...changed, "@odata.etag": null }), unknown],
    [Response.json({ ...changed, "@odata.etag": "*" }), unknown],
    [Response.json(changed, { headers: { ETag: tag } }), unknown],
    [Response.json({ ...changed, "@odata.etag": undefined }, { headers: { ETag: tag } }), unknown],
    [Response.json({ ...changed, subject: "Outlook save" }), unknown],
    [Response.json({ ...changed, id: "copy" }), unknown],
    [Response.json({ ...changed, isDraft: false }), unknown],
    [Response.json({ ...changed, bccRecipients: [recipient("extra@example.test")] }), unknown],
    [Response.json({ ...changed, changeKey: draft.changeKey }), unknown],
    [Response.json({ ...changed, error: "private" }), unknown],
    [Response.json({ ...changed, "@odata.etag": undefined }), { status: "Completed", id: draft.id }],
    [Response.json({ ...changed, changeKey: "V3" }), { status: "Completed", id: draft.id }],
  ];
  const { refs, calls, run } = await fixture(t, ...cases.flatMap(([response]) => [Response.json(draft), response]));
  for (const [, expected] of cases) {
    const { result, review } = await run("mail.editDraft", { id: refs.draft, subject: "New" });
    assert.match(JSON.stringify(review), /stale subject changes.*Body and recipient changes remain unverified.*unsynced/);
    assert.deepEqual(result, expected);
  }
  assert.equal(calls.length, 2 * cases.length);
  assert.equal(calls.filter(r => r.method === "PATCH").length, cases.length);
  for (const call of calls) assert.equal(call.headers.get("If-Match"), call.method === "PATCH" ? tag : null);
});

test("redirects, loss, nonempty 202 and unexpected successes never authorize retry or infer delivery", async t => {
  const replies = [Response.redirect("https://example.test/other", 307), new Error("lost"),
    new Response(null, { status: 204 }), new Response(null, { status: 408 }),
    new Response("private", { status: 202 }),
    new Response(null, { status: 202, headers: { "Content-Length": "7" } }),
    Object.defineProperty(new Response(null, { status: 202 }), "url", { value: origin + "messages" }),
    new Response(null, { status: 503 })];
  const { calls, run } = await fixture(t, ...replies);
  for (const _ of replies) assert.deepEqual((await run("mail.send", compose)).result, { status: "Unknown" });
  assert.equal(calls.length, replies.length);
  assert.ok(calls.every(r => r.url === origin + "sendMail" && r.redirect === "manual"));
});

test("write throttling blocks further prepare calls and reads across connections before dispatch", async t => {
  const { calls, run, reader, grant } = await fixture(t, new Response(null, {
    status: 429, headers: { "Retry-After": "60" },
  }));
  assert.deepEqual((await run("mail.send", compose)).result, { status: "Rejected" });
  const action = mailEffect({ ...grant, lineage: "other" }, "mail.send", compose, reader);
  const review = await action.review();
  assert.throws(() => action.prepare(review, "synthetic"), { code: "throttled" });
  const read = { id: "mail.read", revision: "2", effect: "read", scopes: ["Mail.Read"] };
  await assert.rejects(reader.read({ ...grant, rights: [read] }, "mail.list", {}), { code: "throttled" });
  assert.equal(calls.length, 1);
});

test("a mismatched destination, reply thread or extra draft recipient never yields a usable ID", async t => {
  const { refs, run } = await fixture(t, ...filing("F", "Files"), Response.json(message, { status: 201 }), Response.json(message),
    Response.json({ ...draft, conversationId: "different" }, { status: 201 }),
    Response.json({ ...draft, ccRecipients: [recipient("other@example.test")] }, { status: 201 }));
  assert.deepEqual((await run("mail.move", { id: refs.message, destinationId: refs.folder })).result, { status: "Unknown" });
  assert.deepEqual((await run("mail.createReply", { id: refs.message, body: "hello" })).result, { status: "Unknown" });
  assert.deepEqual((await run("mail.createDraft", compose)).result, { status: "Unknown" });
});

test("a provider success with a different body is uncertain, with no fallback to a new draft", async t => {
  const { refs, calls, run } = await fixture(t, Response.json(draft), Response.json({ ...draft, "@odata.etag": nextTag, changeKey: "V2" }));
  const { result } = await run("mail.editDraft", { id: refs.draft, body: { find: "Dear Pat", replace: "Hi" } });
  assert.deepEqual(result, { status: "Unknown" });
  assert.deepEqual(calls.map(r => r.method), ["GET", "PATCH"]);
});

test("created drafts and replies need the exact reviewed text and format before returning IDs", async t => {
  const bodies = [
    undefined, { content: compose.body }, { contentType: "html", content: compose.body },
    { contentType: "text", content: compose.body + " unexpected text" }, { contentType: "text", content: null },
  ];
  const created = (body: unknown) => Response.json({ ...createdDraft, body }, { status: 201 });
  const { refs, calls, run } = await fixture(t, ...bodies.flatMap(body => [created(body), Response.json(message), created(body)]));
  for (const _ of bodies) {
    assert.deepEqual((await run("mail.createDraft", compose)).result, { status: "Unknown" });
    assert.deepEqual((await run("mail.createReply", { id: refs.message, body: compose.body })).result, { status: "Unknown" });
  }
  assert.equal(calls.length, bodies.length * 3);
});

test("HTML opening edits preserve CRLF and simple Outlook typography byte for byte", () => {
  const css = 'p.MsoNormal, li.MsoNormal, div.MsoNormal {margin:0in; font-size:11.0pt; font-family:"Calibri",sans-serif;}';
  const change = { find: "Dear Pat", replace: "Hello" };
  for (const content of [
    "<body>\r\nDear Pat\r\n</body>",
    '<html>\r\n<head><style>\r\n' + css + '\r\n</style></head><body>\r\n' +
      '<p class="MsoNormal">\r\nDear Pat\r\n</p><img src="cid:1"><blockquote>Quote</blockquote>\r\n</body></html>',
  ]) {
    const result = editBody({ contentType: "html", content }, change);
    assert.equal(result.content, content.replace("Dear Pat", "Hello"));
  }
  assert.throws(() => editBody({ contentType: "html", content: "<body>a\r\nb a\nb</body>" },
    { find: "a\nb", replace: "single" }));
  for (const unsafe of [
    "display:none", "visibility:hidden", "font-size:0", "font-size:1px", "color:#0000", "mso-hide:all", "opacity:0",
    "position:absolute", "margin:-1000px", "font:0/0 a", "font-family:var(--hidden)", "d\\69splay:none",
  ]) {
    const content = '<style>' + css + 'p{' + unsafe + '}</style><p>Dear Pat</p>';
    assert.throws(() => editBody({ contentType: "html", content }, change));
  }
});

test("reply preview binds the sender, original recipients and attachment status even when Reply-To is present", async t => {
  const invalid = ["sender", "from", "replyTo", "toRecipients", "ccRecipients", "bccRecipients", "hasAttachments"];
  const { refs, effect, calls } = await fixture(t, ...invalid.map(key => Response.json({ ...message, [key]: null })),
    Response.json(message), Response.json({ ...message, sender: recipient("different@example.test") }),
    Response.json({ ...message, replyTo: [], hasAttachments: false }));
  const plan = effect("mail.createReply", { id: refs.message, body: "Thanks" });
  for (const _ of invalid) await assert.rejects(plan.review(), { code: "provider_error" });
  const old = await plan.review();
  assert.notDeepEqual(await plan.review(), old);
  assert.throws(() => plan.prepare(old, "synthetic"), { code: "unavailable" });
  const fallback = await plan.review();
  assert.equal(fallback.fields.find(f => f.label === "TO")?.value, "from@example.test");
  assert.equal(fallback.fields.find(f => f.label === "Original non-inline attachments")?.value, "No");
  assert.ok(calls.every(request => request.method === "GET"));
});

test("new drafts and replies with unverifiable or contradictory attachments stay unknown, without retry or send", async t => {
  const variants = [{ hasAttachments: true }, { hasAttachments: undefined }, { attachments: [{}] },
    { attachments: null }, { "attachments@odata.nextLink": "https://example.test" }];
  const responses = variants.flatMap(variant => {
    const value = { ...createdDraft, body: { contentType: "text", content: compose.body }, ...variant };
    return [Response.json(value, { status: 201 }), Response.json(message), Response.json(value, { status: 201 })];
  });
  const { refs, run, calls } = await fixture(t, ...responses);
  for (const _ of variants) {
    assert.deepEqual((await run("mail.createDraft", compose)).result, { status: "Unknown" });
    assert.deepEqual((await run("mail.createReply", { id: refs.message, body: compose.body })).result, { status: "Unknown" });
  }
  assert.equal(calls.length, variants.length * 3);
  assert.ok(calls.every(request => !new URL(request.url).pathname.includes("send")));
});

test("filing uses the canonical Deleted Items ID and keeps explicit removal permission live until dispatch", async t => {
  const removal = () => filing("F", "Papierkorb", "F");
  const { refs, effect, calls, grant, run } = await fixture(t, ...removal(), ...removal(), ...removal(), ...removal(),
    Response.json({ ...message, id: "NEW", parentFolderId: "F" }, { status: 201 }));
  const args = { id: refs.message, destinationId: refs.folder };
  const allowed = [...effectRights, ...rights, removalRight];
  await assert.rejects(effect("mail.move", args).review(), { code: "unavailable" });
  grant.rights = allowed;
  const revoked = effect("mail.move", args);
  const first = await revoked.review();
  assert.equal(first.removal, true);
  assert.match(JSON.stringify(first), /Deleted Items/);
  grant.rights = [...effectRights, ...rights];
  assert.throws(() => revoked.prepare(first, "synthetic"), { code: "unavailable" });
  grant.rights = allowed;
  const changed = effect("mail.move", args);
  const send = changed.prepare(await changed.review(), "synthetic");
  grant.rights = [...effectRights, ...rights];
  await assert.rejects(async () => send(), { code: "unavailable" });
  assert.ok(calls.every(r => r.method === "GET"));
  grant.rights = allowed;
  assert.deepEqual((await run("mail.move", args)).result, { status: "Completed", id: "NEW" });
  assert.equal(calls.filter(r => r.method === "POST").length, 1);
});

test("an ordinary folder called Deleted Items remains a filing target, and an unresolved special folder stops the move", async t => {
  const { refs, run, effect, calls } = await fixture(t, Response.json(message), Response.json({ id: "root" }), Response.json({}),
    ...filing("F", "Deleted Items"),
    Response.json({ ...message, id: "NEW", parentFolderId: "F" }, { status: 201 }));
  const args = { id: refs.message, destinationId: refs.folder };
  await assert.rejects(effect("mail.move", args).review(), { code: "provider_error" });
  const { result, review } = await run("mail.move", args);
  assert.equal(review.removal, undefined);
  assert.equal(result.status, "Completed");
  assert.equal(calls.filter(r => r.method === "POST").length, 1);
});

test("duplicate folder names show both verified paths and bind every ancestor across reviews", async t => {
  const response = (id: string, displayName: string, parentFolderId: string) => Response.json({ id, displayName, parentFolderId });
  const review = (destinationParent: string) => [
    Response.json(message), Response.json({ id: "root" }), Response.json({ id: "D" }),
    response(message.parentFolderId, "Archive", "A"), response("A", "Client", "root"),
    response("F", "Archive", destinationParent), response(destinationParent, "Family", "root"),
  ];
  const { refs, calls, effect } = await fixture(t, ...review("B"), ...review("C"));
  const move = effect("mail.move", { id: refs.message, destinationId: refs.folder });
  const approved = await move.review();
  const fields = Object.fromEntries(approved.fields.map(f => [f.label, f.value]));
  assert.equal(fields["Source folder"], '"Client" / "Archive"');
  assert.equal(fields["Destination folder"], '"Family" / "Archive"');
  const changed = await move.review();
  assert.deepEqual(changed.fields, approved.fields);
  assert.notDeepEqual(changed.preconditions, approved.preconditions);
  assert.throws(() => move.prepare(approved, "synthetic"), { code: "unavailable" });
  assert.equal(calls.length, 14);
  assert.ok(calls.every(call => call.method === "GET"));
});

test("filing refuses cycles, unreadable ancestors and a hidden removal through a child of Deleted Items", async t => {
  const start = (parentFolderId: string) => [...filing("F", "New").slice(0, 4),
    Response.json({ id: "F", displayName: "New", parentFolderId })];
  const { refs, calls, effect } = await fixture(t, ...start("F"), ...start("A"), new Response(null, { status: 403 }),
    ...start("D"), Response.json({ id: "D", displayName: "Bin", parentFolderId: "root" }));
  const move = effect("mail.move", { id: refs.message, destinationId: refs.folder });
  for (let i = 0; i < 3; i++) await assert.rejects(move.review());
  assert.ok(calls.every(call => call.method === "GET"));
});

test("one move review reuses common ancestors and stops before a sixteenth preflight", async t => {
  const folder = (id: string, parentFolderId: string) => Response.json({ id, displayName: id, parentFolderId });
  const start = () => [...filing("F", "Filed").slice(0, 3), folder(message.parentFolderId, "shared")];
  const { refs, effect, calls } = await fixture(t, ...start(), folder("shared", "root"), folder("F", "shared"),
    ...start(), folder("shared", "root"), folder("F", "p0"),
    ...Array.from({ length: 9 }, (_, i) => folder("p" + i, "p" + (i + 1))));
  const move = effect("mail.move", { id: refs.message, destinationId: refs.folder });
  const first = await move.review();
  assert.equal(calls.length, 6);
  assert.deepEqual(first.preconditions?.source, ["shared", message.parentFolderId]);
  await assert.rejects(move.review(), { code: "provider_error" });
  assert.equal(calls.length, 6 + 15);
  assert.throws(() => move.prepare(first, "synthetic"));
});

test("draft edits fail closed on absent, malformed, duplicate or conflicting provider validators", async t => {
  const noTag = { ...draft, "@odata.etag": undefined };
  const failures = [
    ...[undefined, null, 123, "", "V1", "*", '""', 'w/"x"', '"x","y"', 'W/"x"\n', '"' + "x".repeat(513) + '"']
      .map(value => Response.json({ ...draft, "@odata.etag": value })),
    Response.json(noTag, { headers: { ETag: "*" } }),
    Response.json(noTag, { headers: [["ETag", tag], ["ETag", tag]] }),
    Response.json({ ...draft, "@odata.etag": null }, { headers: { ETag: tag } }),
    Response.json(draft, { headers: { ETag: nextTag } }),
  ];
  const { refs, effect, calls } = await fixture(t, ...failures);
  for (const _ of failures) {
    const step = effect("mail.editDraft", { id: refs.draft, subject: "New" });
    await assert.rejects(step.review(), { code: "provider_error" });
    assert.throws(() => step.prepare({ title: "Edit", fields: [], etag: tag }, "synthetic"), { code: "unavailable" });
  }
  assert.equal(calls.length, failures.length);
  assert.ok(calls.every(req => req.method === "GET"));
});

test("only the exact draft validator from the current review reaches the single conditional PATCH", async t => {
  const strong = '"strong-opaque-tag"';
  const headerOnly = () => Response.json({ ...draft, "@odata.etag": undefined }, { headers: { ETag: strong } });
  const { refs, calls, effect, grant } = await fixture(t, Response.json(draft), headerOnly(), headerOnly(),
    Response.json(draft, { headers: { ETag: tag } }), headerOnly(), new Response(null, { status: 412 }));
  const step = effect("mail.editDraft", { id: refs.draft, subject: "New" });
  const old = await step.review();
  const fresh = await step.review();
  assert.equal(fresh.changeKey, old.changeKey);
  assert.notEqual(fresh.etag, old.etag);
  assert.throws(() => step.prepare(old, "synthetic"), { code: "unavailable" });
  const review = await step.review();
  assert.throws(() => step.prepare({ ...review, etag: tag }, "synthetic"), { code: "unavailable" });
  const revoked = step.prepare(await step.review(), "synthetic");
  grant.rights = effectRights.filter(right => right.id !== "mail.editDraft");
  await assert.rejects(revoked(), { code: "unavailable" });
  grant.rights = [...effectRights, ...rights];
  const run = step.prepare(await step.review(), "synthetic");
  assert.deepEqual(await run(), { status: "Rejected", conflict: true });
  await assert.rejects(run(), { code: "unavailable" });
  assert.deepEqual(calls.map(r => r.method), ["GET", "GET", "GET", "GET", "GET", "PATCH"]);
  assert.equal(calls.at(-1)?.headers.get("If-Match"), strong);
  assert.deepEqual(await calls.at(-1)?.json(), { subject: "New" });
});

test("raw or mismatched selectors and stale producer grants cannot reach preview", async t => {
  const { calls, grant, refs, effect } = await fixture(t);
  for (const [op, args] of [
    ["mail.editDraft", { id: draft.id, subject: "New" }],
    ["mail.createReply", { id: message.id, body: "Hello" }],
    ["mail.move", { id: message.id, destinationId: refs.folder }],
    ["mail.move", { id: refs.message, destinationId: "F" }],
  ] as const) assert.throws(() => effect(op, args), { code: "invalid_arguments" });
  for (const [op, args] of [
    ["mail.editDraft", { id: refs.thread, subject: "New" }],
    ["mail.createReply", { id: refs.folder, body: "Hello" }],
    ["mail.move", { id: refs.message, destinationId: refs.draft }],
  ] as const) await assert.rejects(effect(op, args).review(), { code: "invalid_arguments" });
  for (const revision of ["1", "stale"]) {
    grant.rights = [...effectRights, { ...rights[0], revision }];
    await assert.rejects(effect("mail.editDraft", { id: refs.draft, subject: "New" }).review(), { code: "unavailable" });
  }
  for (const [op, revision] of [["mail.move", "1"], ["mail.createDraft", "2"], ["mail.createReply", "2"], ["mail.editDraft", "2"]] as const) {
    grant.rights = effectRights.map(right => right.id === op ? { ...right, revision } : right);
    assert.throws(() => effect(op, effectOperations.find(item => item.op === op)!.example), { code: "unavailable" });
  }
  assert.equal(calls.length, 0);
});

test("an approved draft receipt enables conditional editing with no mailbox read, only while its issuer remains active", async t => {
  const { calls, grant, reader, effect } = await fixture(t,
    Response.json({ ...createdDraft, body: { contentType: "Text", content: compose.body } }, { status: 201 }),
    Response.json(draft), Response.json(draft), Response.json(changed));
  const narrow = effectRights.filter(r => r.id === "mail.createDraft" || r.id === "mail.editDraft");
  grant.rights = narrow;
  const create = effect("mail.createDraft", compose);
  const completed = await create.prepare(await create.review(), "synthetic")();
  assert.equal(completed.status, "Completed");
  assert.match(String(completed.id), referencePattern);
  const edit = effect("mail.editDraft", { id: completed.id, subject: "New" });
  await assert.rejects(reader.read(grant, "mail.get", { id: completed.id }), { code: "unavailable" });
  const first = await edit.review();
  assert.equal(first.expiresAt, completed.referenceExpiresAt);
  const start = edit.prepare(first, "synthetic");
  grant.rights = narrow.filter(r => r.id === "mail.editDraft");
  await assert.rejects(start(), { code: "unavailable" });
  await assert.rejects(edit.review(), { code: "unavailable" });
  grant.rights = narrow;
  const result = await edit.prepare(await edit.review(), "synthetic")();
  assert.equal(result.status, "Completed");
  assert.match(String(result.id), referencePattern);
  assert.notEqual(result.id, completed.id);
  assert.deepEqual(calls.map(r => r.method), ["POST", "GET", "GET", "PATCH"]);
  assert.equal(calls.at(-1)!.headers.get("If-Match"), tag);
  assert.equal(calls.at(-1)!.url, origin + "messages/D%3D");
});

test("approved writes stay completed without an ID if protected receipt storage fails", async t => {
  const { calls, store, effect, refs } = await fixture(t, Response.json(draft), Response.json(changed));
  const edit = effect("mail.editDraft", { id: refs.draft, subject: "New" });
  const start = edit.prepare(await edit.review(), "synthetic");
  store.put = async () => { throw Error("storage failed"); };
  assert.deepEqual(await start(), { status: "Completed" });
  await assert.rejects(start());
  assert.deepEqual(calls.map(r => r.method), ["GET", "PATCH"]);
});

test("folder and conversation drift block preview, including re-parented destination folders", async t => {
  const { grant, store, calls, effect, refs } = await fixture(t,
    Response.json({ ...draft, parentFolderId: "other" }), Response.json({ ...draft, conversationId: "other" }),
    ...filing("F", "Files"));
  const target = { ...draft };
  const child = { id: "F" };
  await issueMail(grant, store, "mail.folderMessages", [target], Date.now() + 60_000, grant.recheck, message.parentFolderId);
  await issueMail(grant, store, "mail.children", [child], Date.now() + 60_000, grant.recheck, "priorParent");
  const edit = effect("mail.editDraft", { id: target.id, subject: "New" });
  await assert.rejects(edit.review(), { code: "provider_error" });
  await assert.rejects(edit.review(), { code: "provider_error" });
  const move = effect("mail.move", { id: refs.message, destinationId: child.id });
  await assert.rejects(move.review(), { code: "provider_error" });
  assert.ok(calls.every(call => call.method === "GET"));
  assert.match(new URL(calls[0]!.url).searchParams.get("$select")!, /conversationId,parentFolderId/);
});

test("moving a message requires exact continuity and issues a destination-bound reference", async t => {
  const moved = { ...message, id: "NEW", changeKey: "new-version", parentFolderId: "F" };
  const detail = { ...moved, isRead: true, receivedDateTime: "2026-01-01T00:00:00Z",
    body: { contentType: "text", content: "Summary" } };
  const { calls, grant, reader, refs, effect } = await fixture(t, ...filing("F", "Filed"), Response.json(moved, { status: 201 }),
    Response.json(detail), Response.json({ ...detail, conversationId: "wrong" }), Response.json({ ...detail, parentFolderId: "wrong" }));
  const plan = effect("mail.move", { id: refs.message, destinationId: refs.folder });
  assert.equal(JSON.parse(plan.transportRevision)[0], 6);
  const review = await plan.review();
  assert.equal(new URL(calls[0]!.url).searchParams.get("$select"),
    "id,changeKey,isDraft,subject,parentFolderId,conversationId,internetMessageId");
  assert.doesNotMatch(JSON.stringify(review), /original@example|internetMessageId/);
  const result = await plan.prepare(review, "synthetic")();
  assert.equal(result.status, "Completed");
  assert.match(String(result.id), referencePattern);
  assert.doesNotMatch(JSON.stringify(result), /NEW|original@example|C\+/);
  const args = { id: result.id };
  const opened = await reader.read(grant, "mail.get", args);
  assert.equal(opened.items[0]!.body, "Summary");
  assert.doesNotMatch(JSON.stringify(opened), /NEW|original@example|parentFolderId|internetMessageId/);
  await assert.rejects(reader.read(grant, "mail.get", args), { code: "provider_error" });
  await assert.rejects(reader.read(grant, "mail.get", args), { code: "provider_error" });
  await assert.rejects(reader.read(grant, "mail.thread", args), { code: "invalid_arguments" });
  assert.equal(calls.filter(request => request.method !== "GET").length, 1);
});

test("a 201 missing or contradicting move evidence stays Unknown without an issued reference or retry", async t => {
  const moved = { ...message, id: "NEW", parentFolderId: "F" };
  const variants = [
    { id: message.id }, { id: undefined }, { parentFolderId: "OTHER" }, { parentFolderId: undefined },
    { isDraft: true }, { isDraft: undefined }, { conversationId: "another" }, { conversationId: undefined },
    { internetMessageId: "<another@example.test>" }, { internetMessageId: undefined }, { internetMessageId: null },
    { subject: "different" }, { subject: undefined },
  ];
  const { calls, store, refs, effect } = await fixture(t, ...variants.flatMap(delta =>
    [...filing("F", "Filed"), Response.json({ ...moved, ...delta }, { status: 201 })]));
  let issued = 0;
  const put = store.put;
  store.put = async (...args) => { issued++; return put(...args); };
  for (const _ of variants) {
    const plan = effect("mail.move", { id: refs.message, destinationId: refs.folder });
    const start = plan.prepare(await plan.review(), "synthetic");
    assert.deepEqual(await start(), { status: "Unknown" });
    await assert.rejects(start());
  }
  assert.equal(issued, 0);
  assert.equal(calls.filter(request => request.method === "POST").length, variants.length);
});

test("move refuses an unidentifiable source, including drafts and a substituted identity at confirmation", async t => {
  const missing = [undefined, null, "", " ", "a\rb", "x".repeat(1025)];
  const other = { ...message, internetMessageId: "<other@example.test>" };
  const { calls, refs, effect } = await fixture(t,
    ...missing.flatMap(internetMessageId => [message, draft].map(item => Response.json({ ...item, internetMessageId }))),
    ...filing("F", "Filed"), Response.json(other), ...filing("F", "Filed").slice(1));
  for (const _ of missing) for (const id of [refs.message, refs.draft]) {
    await assert.rejects(effect("mail.move", { id, destinationId: refs.folder }).review(), { code: "provider_error" });
  }
  const plan = effect("mail.move", { id: refs.message, destinationId: refs.folder });
  const approved = await plan.review();
  const current = await plan.review();
  assert.deepEqual(approved.fields, current.fields);
  assert.notEqual(approved.preconditions!.continuity, current.preconditions!.continuity);
  assert.throws(() => plan.prepare(approved, "synthetic"), { code: "unavailable" });
  assert.ok(calls.every(call => call.method === "GET"));
});

test("a draft creation receipt with no thread still requires verifiable move preflight and response", async t => {
  const responses = [Response.json(draft), ...filing("F", "Filed").slice(1)];
  const { calls, grant, reader, refs, effect } = await fixture(t, ...responses, Response.json({
    ...draft, id: "NEW", parentFolderId: "F", conversationId: "OTHER",
  }, { status: 201 }));
  const ref = await reader.mailResult(grant, "mail.createDraft", draft.id);
  const move = effect("mail.move", { id: ref.id, destinationId: refs.folder });
  const review = await move.review();
  assert.equal(new URL(calls[0]!.url).searchParams.get("$select"),
    "id,changeKey,isDraft,subject,parentFolderId,conversationId,internetMessageId");
  assert.deepEqual(await move.prepare(review, "synthetic")(), { status: "Unknown" });
  assert.equal(calls.filter(r => r.method === "POST").length, 1);
});

test("only a draft can omit all addresses with explicit empty To and no Cc or Bcc", async t => {
  const op = "mail.createDraft";
  const empty = { ...compose, to: [] };
  const saved = { ...createdDraft, toRecipients: [], body: { contentType: "Text", content: compose.body } };
  const { calls, effect, run } = await fixture(t, ...[0, 1].map(() => Response.json(saved, { status: 201 })));
  for (const args of [{ subject: compose.subject, body: compose.body }, { ...empty, to: null },
    { ...empty, cc: compose.to }, { ...empty, bcc: compose.to }, { ...empty, to: [""] }]) {
    for (const key of [op, "mail.send"]) assert.throws(() => effect(key, args), { code: "invalid_arguments" });
  }
  assert.equal(calls.length, 0);
  for (const args of [empty, { ...empty, cc: [], bcc: [] }]) {
    assert.throws(() => effect("mail.send", args), { code: "invalid_arguments" });
    const { review, result } = await run(op, args);
    assert.deepEqual(review.fields.slice(0, 3), ["TO", "CC", "BCC"].map(label => ({ label, value: "(none)" })));
    assert.deepEqual(result, { status: "Completed", id: saved.id });
  }
  assert.equal(calls.length, 2);
  for (const request of calls) {
    assert.equal(request.method, "POST");
    assert.equal(request.url, origin + "messages");
    assert.deepEqual(await request.json(), { subject: compose.subject, body: saved.body,
      toRecipients: [], ccRecipients: [], bccRecipients: [] });
  }
  const args = effectOperations.find(item => item.op === op)?.args;
  assert.deepEqual(args?.required, ["to", "subject", "body"]);
  assert.deepEqual(args?.anyOf, [
    { properties: { to: { minItems: 1 } } },
    { properties: { to: { maxItems: 0 }, cc: { maxItems: 0 }, bcc: { maxItems: 0 } } },
  ]);
  assert.equal(JSON.parse(mailTransportRevision(op))[0], 5);
  assert.equal(JSON.parse(mailTransportRevision("mail.send"))[0], 2);
});

test("an unaddressed draft requires explicit evidence of all three empty recipient lists", async t => {
  const saved = { ...createdDraft, toRecipients: [], body: { contentType: "Text", content: compose.body } };
  const replies = ["toRecipients", "ccRecipients", "bccRecipients"].flatMap(key =>
    [[recipient("unexpected@example.test")], undefined].map(list => Response.json({ ...saved, [key]: list }, { status: 201 })));
  const { run, calls } = await fixture(t, ...replies);
  for (const _ of replies) {
    assert.deepEqual((await run("mail.createDraft", { ...compose, to: [] })).result, { status: "Unknown" });
  }
  assert.equal(calls.length, replies.length);
});
