import assert from "node:assert/strict";
import { test } from "node:test";
import { digest } from "@m365mcp/broker/src/clients.ts";
import { setup, accepted, send } from "./effect-fixture.mjs";
import { Keyring, subject } from "@m365mcp/broker/src/state.ts";
import { cookie, csrf, issuer, oid, other, post, tid } from "@m365mcp/broker/test/flow.mjs";
import { rights } from "@m365mcp/graph/src/catalog.ts";
import { defineChange } from "@m365mcp/graph/src/change.ts";
import { changes as mailChanges } from "@m365mcp/graph/src/changes/mail.ts";
import { actions as mailActions } from "@m365mcp/graph/src/changes/mail-actions.ts";
import { removalRight } from "@m365mcp/graph/src/mail-effect-contracts.ts";
import { changes as peopleChanges } from "@m365mcp/graph/src/changes/people.ts";
import { changes as notesChanges } from "@m365mcp/graph/src/changes/onenote.ts";
import { changes as taskChanges } from "@m365mcp/graph/src/changes/tasks.ts";
import { changes as teamChanges } from "@m365mcp/graph/src/changes/teams.ts";
import { reads as mailReads } from "@m365mcp/graph/src/reads/mail.ts";
import { reads as taskReads } from "@m365mcp/graph/src/reads/tasks.ts";
import { reads as teamReads } from "@m365mcp/graph/src/reads/teams.ts";
import { approvedChange } from "../src/approval-registrations.ts";
import { renderApproval } from "../src/approval.ts";
import { defineRead } from "@m365mcp/graph/src/contracts.ts";
import { effectRegistry } from "@m365mcp/graph/src/effect-registry.ts";
import { effectRoutes } from "@m365mcp/graph/src/mail-effects.ts";
import { referencePattern } from "@m365mcp/graph/src/references.ts";
import { MailReader } from "@m365mcp/graph/src/transport.ts";
import { effects, newIntentId } from "../src/effects.ts";

// Issue the same short-lived, grant-bound references as an ordinary client.
async function mailRefs(f, account, id, folders = []) {
  const saved = f.graph;
  try {
    f.graph = request => {
      const path = new URL(request.url).pathname;
      assert.equal(request.method, "GET");
      if (path === "/v1.0/me/messages") return Response.json({ value: [{
        id, conversationId: "thread", subject: "Example", from: null, receivedDateTime: "2026-01-01T00:00:00Z", isRead: false,
      }] });
      assert.equal(path, "/v1.0/me/mailFolders");
      return Response.json({ value: folders.map(id => ({ id, displayName: "Folder", childFolderCount: 0, unreadItemCount: 0 })) });
    };
    const [message] = (await account.read("mail.list")).items;
    const refs = folders.length ? (await account.read("mail.folders")).items.map(row => row.id) : [];
    for (const ref of [message.id, message.conversationId, ...refs]) assert.match(ref, referencePattern);
    return { id: message.id, conversationId: message.conversationId, folders: refs };
  } finally {
    f.graph = saved;
  }
}

async function moveRequest(f, account, source, destination) {
  const { id, folders: [destinationId] } = await mailRefs(f, account, source, [destination]);
  return { op: "mail.move", args: { id, destinationId } };
}

test("independent account and CSRF checks, inert exact preview, one durable claim for concurrent approvals", async t => {
  const { f, connect, calls, row, preview, restart } = setup(t);
  const account = await connect();
  const intentId = newIntentId();
  const [first, second] = await Promise.all([account.propose(send, intentId), account.propose(send, intentId)]);
  assert.equal((await preview(first, { oid: other })).status, 400);
  const page = await preview(second);
  const html = await page.clone().text();
  assert.match(html, /Send new message/);
  assert.match(html, /aria-describedby="consequence"[^>]*>Send message now/);
  assert.match(html, /id="consequence"/);
  assert.ok(html.indexOf("Approving sends this message now") > html.indexOf("</dl>"));
  assert.match(html, /hidden@example.test/);
  assert.match(html, /&lt;img/);
  assert.match(html, /&lt;script&gt;bad\(\)&lt;\/script&gt;/);
  const csp = page.headers.get("Content-Security-Policy");
  const nonce = /script-src 'nonce-([\w-]+)'/.exec(csp)?.[1];
  assert.ok(nonce);
  assert.equal(html.match(/<script/gi)?.length, 1);
  assert.ok(html.includes(`<script nonce="${nonce}">`));
  assert.doesNotMatch(html.slice(html.indexOf("<body")), /<img|<script/i);
  assert.equal(page.headers.get("X-Frame-Options"), "DENY");
  assert.match(page.headers.get("Cache-Control"), /no-store/);
  const serialized = JSON.stringify(row(intentId));
  for (const value of [intentId, first.approvalUrl, tid, send.args.subject, send.args.to[0], send.op]) {
    assert.ok(!serialized.includes(value));
  }
  await assert.rejects(account.propose({ ...send, args: { ...send.args, bcc: [] } }, intentId), /invalid_arguments/);
  const duplicate = await preview(await account.propose(send, intentId));
  assert.equal((await f.consent(page, [], "allow", { Cookie: cookie(duplicate) })).status, 400);
  assert.equal((await f.consent(page, [], "allow", { Origin: "https://other.example" })).status, 400);
  assert.equal(calls.length, 0);
  f.graph = () => {
    const claimed = row(intentId);
    assert.equal(claimed.proposal, null);
    assert.equal(claimed.unresolved, 1);
    return accepted();
  };
  const results = await Promise.all([f.consent(page), f.consent(duplicate)]);
  assert.deepEqual(results.map(r => r.status).sort(), [200, 400]);
  assert.equal((await f.consent(page)).status, 400);
  restart();
  assert.equal((await account.status(intentId)).status, "Accepted");
  assert.match((await account.status(intentId)).guidance, /Delivery is unconfirmed/);
  assert.equal((await account.propose(send, intentId)).status, "Accepted");
  assert.equal((await account.propose(send, intentId)).approvalUrl, undefined);
  assert.equal(calls.length, 1);
});

test("lost response survives restart and verified replacement, unknown needs independent reconciliation for new work", async t => {
  const { f, connect, calls, preview, restart, row } = setup(t);
  const first = await connect();
  const proposal = await first.propose();
  const stale = await preview(await first.propose());
  f.graph = () => { throw Error("lost response"); };
  assert.match(await (await f.consent(await preview(proposal))).text(), /Unknown.*Sent Items/);
  assert.equal((await f.consent(stale)).status, 400);
  restart();
  const fresh = await connect();
  assert.equal((await fresh.status(proposal.intentId)).status, "Unavailable");
  await assert.rejects(fresh.propose(send, proposal.intentId), /unavailable/);
  const replacement = await connect([send.op], first.access);
  const unknown = await replacement.propose(send, proposal.intentId);
  assert.equal(unknown.status, "Unknown");
  assert.equal(unknown.approvalUrl, undefined);
  const next = await replacement.propose({ ...send, args: { ...send.args, subject: "Independent request" } });
  const page = await preview(next);
  const ack = (await page.clone().text()).match(/name="acknowledgment" value="([^"]+)"/)[1];
  assert.equal((await f.consent(page)).status, 400);
  const submit = async (review, acknowledgment) => f.broker.fetch(post(issuer + "/oauth/consent",
    { csrf: await csrf(review), decision: "allow", acknowledgment }, { Origin: issuer, Cookie: cookie(review) }));
  assert.equal((await submit(await preview(await fresh.propose()), ack)).status, 400);
  assert.equal(calls.length, 1);
  f.graph = accepted;
  const current = await preview(await replacement.propose({ ...send, args: { ...send.args, subject: "Independent request" } }, next.intentId));
  assert.equal((await submit(current, ack)).status, 200);
  assert.equal(calls.length, 2);
  assert.equal((await replacement.status(proposal.intentId)).status, "Unknown");
  assert.equal(row(proposal.intentId).unresolved, 0);
  await f.revoke(replacement.access);
  assert.equal(row(proposal.intentId).receipt, null);
  await assert.rejects(fresh.propose(send, proposal.intentId), /unavailable/);
});

test("cancellation, expiry and reduction erase proposals without allowing stale approvals", async t => {
  let now = Date.now();
  t.mock.method(Date, "now", () => now);
  const { f, connect, calls, preview, row, ledger } = setup(t);
  const account = await connect([send.op, "mail.read"]);
  const canceled = await account.propose();
  await f.consent(await preview(canceled), [], "cancel");
  assert.equal((await account.status(canceled.intentId)).status, "NotSent");
  assert.equal(row(canceled.intentId).proposal, null);
  const expiring = await account.propose();
  const page = await preview(expiring);
  assert.equal(ledger.nextExpiry(), now + 600_000);
  now += 600_000;
  assert.equal((await f.consent(page)).status, 400);
  assert.equal((await account.status(expiring.intentId)).status, "NotSent");
  await f.broker.alarm();
  assert.equal(row(expiring.intentId).proposal, null);
  const pending = await account.propose();
  const stale = await preview(pending);
  await f.consent(await f.review(["mail.read"], account.access));
  assert.equal((await f.consent(stale)).status, 400);
  assert.equal(row(pending.intentId).proposal, null);
  assert.equal(calls.length, 0);
});

test("receipt expiry never grants a new send, even when the duplicate marker is gone", async t => {
  let now = Date.now();
  t.mock.method(Date, "now", () => now);
  const { f, connect, calls, preview, ledger } = setup(t);
  const account = await connect();
  const request = await account.propose();
  await f.consent(await preview(request));
  assert.equal(ledger.nextExpiry(), now + 30 * 86400_000);
  now += 30 * 86400_000;
  await f.broker.alarm();
  assert.equal(ledger.nextExpiry(), null);
  const fresh = await connect();
  assert.equal((await fresh.status(request.intentId)).status, "Unavailable");
  await assert.rejects(fresh.propose(send, request.intentId), /unavailable/);
  assert.equal(calls.length, 1);
});

test("a failed claim commit releases no send and a failed result commit never permits a retry", async t => {
  const { f, connect, calls, preview, sql, restart } = setup(t);
  const account = await connect();
  const unsent = await account.propose();
  const page = await preview(unsent);
  const transaction = f.db.transactionSync.bind(f.db);
  let fault = true;
  f.db.transactionSync = fn => transaction(() => {
    const result = fn();
    if (fault && sql.exec("SELECT id FROM m365_effects WHERE unresolved=1").length) throw Error("commit failed");
    return result;
  });
  await f.consent(page);
  assert.equal(calls.length, 0);
  assert.equal((await account.status(unsent.intentId)).status, "NotSent");
  fault = false;
  const lost = await account.propose();
  sql.exec(`CREATE TRIGGER fail_receipt BEFORE UPDATE ON m365_effects
    WHEN OLD.unresolved=1 BEGIN SELECT RAISE(ABORT,'disk failure'); END`);
  await f.consent(await preview(lost));
  restart();
  assert.equal((await account.propose(send, lost.intentId)).status, "Unknown");
  assert.equal(calls.length, 1);
});

for (const stage of ["renewal", "dispatch"]) {
  test(`revocation during ${stage} blocks late disclosure and further dispatch`, async t => {
    const { f, connect, calls, preview, row, restart } = setup(t);
    if (stage === "renewal") f.upstream.fields.expires_in = 20;
    const account = await connect();
    const proposal = await account.propose();
    const page = await preview(proposal);
    const started = Promise.withResolvers();
    const finish = Promise.withResolvers();
    const pause = async () => { started.resolve(); await finish.promise; return accepted(); };
    if (stage === "renewal") f.upstream.beforeToken = pause;
    else f.graph = pause;
    const result = f.consent(page);
    await started.promise;
    await f.revoke(account.access);
    finish.resolve();
    const response = await result;
    assert.equal(response.status, 400);
    assert.doesNotMatch(await response.text(), /Accepted|Unknown|Private subject/);
    assert.equal(calls.length, stage === "renewal" ? 0 : 1);
    assert.equal(row(proposal.intentId).receipt, null);
    assert.equal(row(proposal.intentId).proposal, null);
    assert.equal(row(proposal.intentId).unresolved, stage === "dispatch" ? 1 : 0);
    if (stage === "dispatch") {
      restart();
      const fresh = await connect();
      assert.equal((await fresh.status(proposal.intentId)).status, "Unavailable");
      await assert.rejects(fresh.propose(send, proposal.intentId), /unavailable/);
      const next = await fresh.propose({ ...send, args: { ...send.args, subject: "New message" } });
      const review = await preview(next);
      const html = await review.clone().text();
      assert.match(html, /required name="acknowledgment"/);
      assert.match(html, /Cancel if you cannot identify it/);
      assert.doesNotMatch(html, /Private subject/);
      assert.ok(!html.includes(proposal.intentId));
      assert.equal((await f.consent(review)).status, 400);
      assert.equal(row(proposal.intentId).unresolved, 1);
      assert.equal(calls.length, 1);
    }
  });
}

test("mail reviews require the original actor, producer, kind and current reference at confirmation", async t => {
  let now = Date.now();
  t.mock.method(Date, "now", () => now);
  const { f, connect, preview, calls, ledger, row } = setup(t);
  const op = "mail.move";
  const account = await connect(["mail.read", op]);
  const { grant } = account;
  const { id, conversationId, folders: [destinationId] } = await mailRefs(f, account, "source", ["destination"]);
  const input = { op, args: { id, destinationId }, rev: grant.rev };
  const initial = calls.length;
  for (const args of [
    { id: "source", destinationId }, { id, destinationId: "destination" },
    { id: conversationId, destinationId }, { id: destinationId, destinationId }, { id, destinationId: id },
  ]) await assert.rejects(account.propose({ op, args }), /invalid_arguments/);
  for (const patch of [
    { identity: { ...grant.identity, oid: other } }, { clientId: "another" },
    { generation: grant.generation + 1 }, { revision: grant.revision + 1 }, { policyVersion: "other" },
    { rights: grant.rights.filter(r => r.id !== "mail.read") },
    ...["mail.read", op].flatMap(right => [{ revision: "1" }, { scopes: [] }, { effect: "send" }]
      .map(delta => ({ rights: grant.rights.map(r => r.id === right ? { ...r, ...delta } : r) }))),
  ]) {
    await assert.rejects(ledger.propose({ ...grant, ...patch }, { ...input, intentId: newIntentId() }),
      /invalid_arguments|invalid_cursor|unavailable/);
  }
  assert.equal(calls.length, initial);
  const expiry = now + 600_000;
  now += 120_000;
  const source = { id: "source", internetMessageId: "<original@example.test>", conversationId: "other", changeKey: "v1", isDraft: false,
    subject: "Subject", parentFolderId: "inbox" };
  f.graph = request => {
    const name = new URL(request.url).pathname.split("/").at(-1);
    if (name === source.id) return Response.json(source);
    if (name === "msgfolderroot") return Response.json({ id: "root" });
    return Response.json({ id: name, displayName: name, parentFolderId: "root" });
  };
  await assert.rejects(account.propose(input), /provider_error/);
  source.conversationId = "thread";
  const proposal = await account.propose(input);
  assert.equal(row(proposal.intentId).deadline, expiry);
  now = expiry - 1;
  const page = await preview(proposal);
  now = expiry;
  assert.equal((await f.consent(page)).status, 400);
  assert.equal((await account.status(proposal.intentId)).status, "NotSent");
  await assert.rejects(account.propose(input), /invalid_arguments/);
  assert.ok(calls.every(request => request.method === "GET"));
});

test("approved draft receipts support another exact edit without granting reads and expire independently of status", async t => {
  let now = Date.now();
  t.mock.method(Date, "now", () => now);
  const { f, connect, preview, calls, row, sql, ledger, restart } = setup(t);
  const create = { ...send, op: "mail.createDraft" };
  const op = "mail.editDraft";
  const account = await connect([create.op, op]);
  const { grant } = account;
  const saved = { id: "draftId", isDraft: true, hasAttachments: false, ccRecipients: [],
    changeKey: "v1", "@odata.etag": 'W/"V1"' };
  f.graph = async request => {
    if (request.method === "POST") {
      Object.assign(saved, await request.clone().json());
      return Response.json(saved, { status: 201 });
    }
    assert.equal(new URL(request.url).pathname, "/v1.0/me/messages/draftId");
    return Response.json(saved);
  };
  const proposal = await account.propose(create);
  const { intentId } = proposal;
  assert.match(await (await f.consent(await preview(proposal))).text(), /Completed/);
  restart();
  const result = await account.status(intentId);
  assert.match(result.id, referencePattern);
  assert.doesNotMatch(JSON.stringify(result), /draftId|referenceGrant|referenceExpiresAt/);
  await assert.rejects(account.read("mail.get", { id: result.id }), /unavailable/);
  const edit = { op, args: { id: result.id, subject: "New subject" } };
  const pending = await account.propose(edit);
  assert.equal(row(intentId).mailbox, row(pending.intentId).mailbox);
  const stale = { ...grant, rights: grant.rights.map(r => r.id === create.op ? { ...r, revision: "1" } : r) };
  assert.equal((await ledger.status(stale, intentId)).status, "Unavailable");
  await assert.rejects(ledger.propose(stale, { ...edit, rev: grant.rev, intentId: newIntentId() }), /unavailable/);
  const legacy = row(intentId);
  const keys = new Keyring(f.env, f.options.audience);
  const aad = ["m365:receipt:v1", legacy.id, legacy.lineage, legacy.mailbox, legacy.expires, grant.clientId];
  const receipt = keys.open(aad, legacy.receipt);
  delete receipt.referenceGrant;
  for (const id of ["draftId", result.id]) {
    sql.exec("UPDATE m365_effects SET receipt=? WHERE id=?", keys.seal(aad, { ...receipt, id }), legacy.id);
    const old = await account.propose(create, intentId);
    assert.equal(old.status, "Completed");
    assert.equal(old.id, undefined);
  }
  sql.exec("UPDATE m365_effects SET receipt=? WHERE id=?", legacy.receipt, legacy.id);
  assert.equal((await account.status(intentId)).id, result.id);
  const revised = await ledger.status({ ...grant, revision: grant.revision + 1 }, intentId);
  assert.equal(revised.status, "Completed");
  assert.equal(revised.id, undefined);
  now += 600_000;
  const expired = await account.status(intentId);
  assert.equal(expired.status, "Completed");
  assert.equal(expired.id, undefined);
  await assert.rejects(account.propose(edit), /invalid_arguments/);
  assert.deepEqual(calls.map(request => request.method), ["POST", "GET"]);
});

test("reviewed draft edits serialize across connections and competing edits need a fresh diff", async t => {
  const { f, connect, preview, calls, row } = setup(t);
  const op = "mail.editDraft";
  const first = await connect(["mail.read", op]);
  const second = await connect(["mail.read", op]);
  const edit = { op, args: { id: (await mailRefs(f, first, "draftId")).id, subject: "New subject" } };
  const otherRef = (await mailRefs(f, second, "draftId")).id;
  assert.notEqual(edit.args.id, otherRef);
  await assert.rejects(second.propose(edit), /invalid_arguments/);
  const draft = {
    id: "draftId", conversationId: "thread", isDraft: true, changeKey: "v1", "@odata.etag": 'W/"V1"', subject: "Draft",
    toRecipients: [{ emailAddress: { address: "original@example.test" } }], ccRecipients: [], bccRecipients: [],
  };
  const started = Promise.withResolvers();
  const resume = Promise.withResolvers();
  f.graph = async request => {
    if (request.method === "GET") return Response.json(draft);
    started.resolve();
    await resume.promise;
    Object.assign(draft, { changeKey: "v2", "@odata.etag": 'W/"V2"', subject: edit.args.subject });
    return Response.json(draft);
  };
  const a = await first.propose(edit);
  const alternative = { op, args: { id: otherRef, subject: "Another subject" } };
  const b = await second.propose(alternative);
  assert.equal(row(a.intentId).mailbox, row(b.intentId).mailbox);
  const reviewA = await preview(a);
  const reviewB = await preview(b);
  const stale = await preview(await second.propose(alternative, b.intentId));
  assert.match(await reviewA.clone().text(), /Outlook.*save/i);
  const result = f.consent(reviewA);
  await started.promise;
  assert.equal((await f.consent(reviewB)).status, 400);
  resume.resolve();
  assert.equal((await result).status, 200);
  const resultA = await first.status(a.intentId);
  assert.equal(resultA.status, "Completed");
  assert.match(resultA.id, referencePattern);
  assert.notEqual(resultA.id, edit.args.id);
  assert.match(await (await f.consent(stale)).text(), /fresh review/);
  assert.equal((await second.status(b.intentId)).status, "NotSent");
  const patches = calls.filter(r => r.method === "PATCH");
  assert.equal(patches.length, 1);
  assert.equal(patches[0].headers.get("If-Match"), 'W/"V1"');
  assert.deepEqual(await patches[0].json(), { subject: edit.args.subject });
  const updated = await preview(await second.propose(alternative));
  assert.match(await updated.text(), /New subject/);
});

test("draft updates bind the reviewed ETag, reject stale versions and never retry a failed condition", async t => {
  const { f, connect, preview, calls, restart } = setup(t);
  const op = "mail.editDraft";
  const account = await connect(["mail.read", op]);
  const edit = { op, args: { id: (await mailRefs(f, account, "draftId")).id, subject: "Revised" } };
  const draft = { id: "draftId", conversationId: "thread", isDraft: true, subject: "Old", changeKey: "v1",
    toRecipients: [{ emailAddress: { address: "recipient@example.test" } }], ccRecipients: [], bccRecipients: [] };
  let tag;
  f.graph = request => request.method === "GET" ? Response.json(draft, { headers: tag ? { ETag: tag } : {} })
    : new Response(null, { status: 412 });
  await assert.rejects(account.propose(edit), /provider_error/);
  tag = 'W/"first"';
  const old = await preview(await account.propose(edit));
  tag = 'W/"second"';
  assert.match(await (await f.consent(old)).text(), /Not sent/);
  assert.ok(calls.every(r => r.method === "GET"));
  const current = await account.propose(edit);
  for (const [lang, subject, remaining, sync] of [
    ["es", "rechazó cambios en el asunto", "cuerpo y los destinatarios", "sin sincronizar"],
    ["ja", "古いバージョンの件名の変更を拒否", "本文と宛先の変更は未検証", "未同期"],
    ["en", "rejected stale subject changes", "Body and recipient changes remain unverified", "unsynced"],
  ]) {
    const page = await preview(await account.propose(edit, current.intentId), {}, lang);
    const html = await page.clone().text();
    assert.ok(html.includes(subject) && html.includes(remaining) && html.includes(sync));
    assert.doesNotMatch(html, /Send message now|W\/&quot;second&quot;/);
    if (lang === "en") assert.match(await (await f.consent(page)).text(), /Rejected.*fresh review/);
  }
  restart();
  const receipt = await account.propose(edit, current.intentId);
  assert.equal(receipt.status, "Rejected");
  assert.equal(receipt.approvalUrl, undefined);
  const writes = calls.filter(r => r.method !== "GET");
  assert.equal(writes.length, 1);
  assert.equal(writes[0].method, "PATCH");
  assert.equal(writes[0].headers.get("If-Match"), tag);
  assert.deepEqual(await writes[0].json(), { subject: "Revised" });
});

test("successful move and rejected draft are separate receipts and cannot be substituted", async t => {
  const { f, connect, preview, calls, row, sql } = setup(t);
  const create = { ...send, op: "mail.createDraft" };
  const account = await connect(["mail.read", "mail.move", create.op]);
  const move = await moveRequest(f, account, "source", "destination");
  f.graph = request => {
    const path = new URL(request.url).pathname;
    if (path.endsWith("/mailFolders/deleteditems")) return Response.json({ id: "removedFolder" });
    if (path.endsWith("/mailFolders/msgfolderroot")) return Response.json({ id: "root" });
    if (path.endsWith("/mailFolders/inbox")) return Response.json({ id: "inbox", displayName: "Inbox", parentFolderId: "root" });
    if (path.endsWith("/mailFolders/destination")) return Response.json({ id: "destination", displayName: "Filed", parentFolderId: "root" });
    if (path.endsWith("/messages/source")) return Response.json({
      id: "source", internetMessageId: "<original@example.test>", conversationId: "thread",
      changeKey: "version", isDraft: false, subject: "Subject", parentFolderId: "inbox",
    });
    if (path.endsWith("/source/move")) return Response.json({
      id: "movedId", internetMessageId: "<original@example.test>", conversationId: "thread",
      subject: "Subject", parentFolderId: "destination", isDraft: false,
    }, { status: 201 });
    return new Response(null, { status: 403 });
  };
  const moved = await account.propose(move);
  await f.consent(await preview(moved));
  const draft = await account.propose(create);
  await f.consent(await preview(draft));
  const result = await account.status(moved.intentId);
  assert.equal(result.status, "Completed");
  assert.match(result.id, referencePattern);
  assert.equal((await account.status(draft.intentId)).status, "Rejected");
  assert.equal(calls.filter(r => r.method === "POST").length, 2);
  sql.exec("UPDATE m365_effects SET receipt=? WHERE id=?", row(moved.intentId).receipt, digest(draft.intentId));
  await assert.rejects(account.status(draft.intentId));
  const legacy = row(moved.intentId);
  assert.ok(!JSON.stringify(legacy).includes("movedId"));
  const keys = new Keyring(f.env, f.options.audience);
  const grant = account.grant;
  const aad = ["m365:receipt:v1", legacy.id, legacy.lineage, legacy.mailbox, legacy.expires, grant.clientId];
  const receipt = keys.open(aad, legacy.receipt);
  assert.doesNotMatch(JSON.stringify(receipt), /original@example|internetMessageId|movedId/);
  receipt.referenceGrant = digest(JSON.stringify(["m365:mail-reference:v2",
    grant.rights.find(r => r.id === "mail.move").revision, grant.generation, grant.revision, grant.rev, grant.policyVersion]));
  sql.exec("UPDATE m365_effects SET receipt=? WHERE id=?", keys.seal(aad, receipt), legacy.id);
  const prior = await account.status(moved.intentId);
  assert.equal(prior.status, "Completed");
  assert.equal(prior.id, undefined);
});

test("a substituted proposal, stale execution revision or changed contract cannot authorize a write", async t => {
  const { f, connect, preview, calls, row, sql, ledger } = setup(t);
  const account = await connect();
  await assert.rejects(ledger.propose(account.grant, { ...send, rev: "old", intentId: newIntentId() }), /unavailable/);
  const first = await account.propose();
  const second = await account.propose({ ...send, args: { ...send.args, subject: "Substitute" } });
  const page = await preview(first);
  sql.exec("UPDATE m365_effects SET proposal=? WHERE id=?", row(second.intentId).proposal, digest(first.intentId));
  assert.ok(!(await f.consent(page)).ok);
  const drift = await preview(second);
  const route = effectRoutes.find(entry => entry.path === "/me/sendMail");
  const original = route.version;
  try {
    route.version = "beta";
    assert.equal((await f.consent(drift)).status, 400);
  } finally {
    route.version = original;
  }
  const old = await preview(await account.propose());
  f.options.rights = rights.map(right => right.id === send.op ? { ...right, revision: "2" } : right);
  f.restart();
  assert.ok(!(await f.consent(old)).ok);
  assert.equal(calls.length, 0);
});

test("an ambiguous beta dispatch retains its receipt without a fallback after route replacement", async t => {
  const { f, connect, preview, calls, restart } = setup(t);
  const account = await connect();
  const route = effectRoutes.find(entry => entry.path === "/me/sendMail");
  const original = route.version;
  const intentId = newIntentId();
  try {
    route.version = "beta";
    f.graph = () => new Response(null, { status: 503 });
    const proposal = await account.propose(send, intentId);
    assert.match(await (await f.consent(await preview(proposal))).text(), /Unknown/);
  } finally {
    route.version = original;
  }
  restart();
  assert.equal((await account.propose(send, intentId)).status, "Unknown");
  assert.deepEqual(calls.map(request => new URL(request.url).pathname), ["/beta/me/sendMail"]);
});

test("a reduction after dispatch withholds the result and preserves the claim across a revision change", async t => {
  const { f, connect, preview, calls, ledger } = setup(t);
  const account = await connect(["mail.read", send.op]);
  const page = await f.review([send.op], account.access);
  const proposal = await account.propose();
  f.graph = async () => {
    await f.consent(page);
    return accepted();
  };
  const response = await f.consent(await preview(proposal));
  assert.equal(response.status, 400);
  assert.doesNotMatch(await response.text(), /Accepted|Unknown/);
  f.options.handle = async (_, grant) => Response.json(await ledger.status(grant, proposal.intentId));
  assert.equal((await (await f.call(account.access)).json()).status, "Unknown");
  assert.equal(calls.length, 1);
});

test("localized approval verbs and consequences stay separate from untrusted mail text", async t => {
  const { connect, preview, calls } = setup(t);
  const account = await connect();
  for (const [language, subject, verb, consequence, details] of [
    ["es-MX", "Asunto", "Enviar mensaje ahora", "el mensaje se enviará ahora", "Detalles de la solicitud"],
    ["ja", "件名", "今すぐ送信", "全員に今すぐ送信", "リクエストの詳細"],
  ]) {
    const html = await (await preview(await account.propose(), {}, language)).text();
    for (const text of [subject, verb, consequence, details, send.args.subject]) assert.ok(html.includes(text), text);
    assert.doesNotMatch(html, /Send message now|Approving sends|<script>bad/);
  }
  assert.equal(calls.length, 0);
});

const label = { en: "Rename task", es: "Cambiar título", ja: "タスク名を変更" };
const sample = {
  source: "Planner", topic: "tasks.planner", terms: "task", label,
  description: "Example task.", revision: "1", version: "v1.0",
};
const list = defineRead({
  ...sample, op: "tasks.assigned", method: "GET", effect: "read", scope: "Tasks.Read", target: "me",
  path: "/me/planner/tasks", operationId: "me.planner.ListTasks", documentation: "planneruser-list-tasks",
  example: {}, paging: "page", fields: { id: "id" }, produces: { field: "id", kind: "task" },
});
const path = "/planner/tasks/{plannerTask-id}";
const rename = defineChange({
  ...sample, op: "tasks.rename", scope: "Tasks.ReadWrite", target: "planner", path,
  operationId: "planner.UpdateTasks", documentation: "plannertask-update", ids: { "plannerTask-id": "task" },
  guidance: { consequence: "All plan members see this change.", reconcile: "Check Planner.", changed: "Review the latest task." },
  consumes: { task: { kind: "task", from: [list.operation.op], global: true } },
  preflight: { path, operationId: "planner.GetTasks", documentation: "plannertask-get", display: "title" },
  method: "PATCH", status: 204, fields: ["title"], guard: "etag", example: { task: "abc", title: "New" },
});
const sampleChange = {
  change: rename, scope: "shared", submitLabel: label,
  translations: {
    es: { consequence: "Los miembros verán el cambio.", reconcile: "Comprueba Planner.", changed: "Revisa la tarea." },
    ja: { consequence: "全員に反映されます。", reconcile: "Planner を確認してください。", changed: "タスクを再確認してください。" },
  },
};

test("additional changes require deliberate registration of an intact compiled contract and approval text", t => {
  const { sql, f } = setup(t);
  const keys = new Keyring(f.env, f.options.audience);
  const reader = new MailReader(() => assert.fail(), sql);
  assert.throws(() => effectRegistry([])({}, rename.right.id, {}, reader), /unavailable/);
  assert.throws(() => effectRegistry([{ ...rename }]), /Uncompiled/);
  assert.throws(() => effectRegistry([rename, rename]), /Invalid change/);
  assert.throws(() => effects(sql, keys, reader, [{ ...approvedChange(mailChanges[0]), scope: "shared" }]), /Invalid root creation/);
  assert.throws(() => effects(sql, keys, reader, [{ ...sampleChange, scope: "personal" }]), /Invalid change scope/);
  assert.throws(() => effects(sql, keys, reader, [{ ...sampleChange, submitLabel: { ...label, ja: "" } }]), /Incomplete/);
});

function taskFixture(t) {
  const state = setup(t, [list], [sampleChange]);
  const { f, connect } = state;
  const target = { id: "taskId", title: "Original", "@odata.etag": 'W/"1"' };
  f.graph = request => {
    if (request.method !== "GET") return new Response(null, { status: 204 });
    if (new URL(request.url).pathname.endsWith("/me/planner/tasks")) return Response.json({ value: [target, { id: "otherTask" }] });
    return Response.json(new URL(request.url).pathname.endsWith("/otherTask") ? { ...target, id: "otherTask" } : target);
  };
  async function connection() {
    const account = await connect([list.right.id, rename.right.id]);
    const { items } = await account.read(list.right.id);
    const request = (index = 0) => ({ op: rename.right.id, args: { task: items[index].id, title: "New" } });
    return { ...account, request };
  }
  return { ...state, connection, target };
}

test("shared changes use resolved targets across connections, with independent recovery and no implicit replay", async t => {
  const { f, connection, calls, preview, restart, row } = taskFixture(t);
  const a = await connection();
  const b = await connection();
  const reads = calls.length;
  await assert.rejects(a.propose(b.request()));
  assert.equal(calls.length, reads);
  const first = await a.propose(a.request());
  const other = await b.propose(b.request());
  const unrelated = await b.propose(b.request(1));
  assert.equal(row(first.intentId).mailbox, row(other.intentId).mailbox);
  assert.notEqual(row(first.intentId).mailbox, row(unrelated.intentId).mailbox);
  const page = await preview(first);
  const html = await page.clone().text();
  assert.match(html, /All plan members see this change/);
  assert.doesNotMatch(html, /Outlook|ref_/);
  const concurrent = await preview(other);
  const started = Promise.withResolvers();
  const resume = Promise.withResolvers();
  const get = f.graph;
  f.graph = async request => {
    if (request.method !== "PATCH") return get(request);
    started.resolve();
    await resume.promise;
    throw Error("response dropped");
  };
  const pending = f.consent(page);
  await started.promise;
  assert.equal((await f.consent(concurrent)).status, 400);
  resume.resolve();
  assert.match(await (await pending).text(), /Unknown.*Check Planner/);
  restart();
  assert.equal((await b.status(first.intentId)).status, "Unavailable");
  assert.equal((await a.propose(a.request(), first.intentId)).status, "Unknown");
  assert.equal((await a.status(first.intentId)).guidance, "Check Planner.");
  const next = await preview(await b.propose(b.request(), other.intentId), {}, "es");
  const warning = await next.clone().text();
  assert.match(warning, /Comprueba el cambio anterior en su destino/);
  assert.match(warning, /Los miembros verán/);
  assert.doesNotMatch(warning, /Outlook|Sent Items/);
  assert.equal((await f.consent(next)).status, 400);
  const separate = await preview(unrelated);
  assert.doesNotMatch(await separate.clone().text(), /acknowledgment/);
  f.graph = get;
  assert.match(await (await f.consent(separate)).text(), /Accepted.*Completion is unconfirmed.*Check Planner/);
  const writes = calls.filter(r => r.method === "PATCH");
  assert.deepEqual(writes.map(r => new URL(r.url).pathname), ["/v1.0/planner/tasks/taskId", "/v1.0/planner/tasks/otherTask"]);
  assert.ok(writes.every(r => r.headers.get("If-Match") === 'W/"1"'));
});

test("a stale precondition or expired resource proof stops a compiled change before its write", async t => {
  let now = Date.now();
  t.mock.method(Date, "now", () => now);
  const { f, connection, calls, preview, target, row } = taskFixture(t);
  const account = await connection();
  const first = await account.propose(account.request());
  const page = await preview(first);
  target["@odata.etag"] = 'W/"2"';
  assert.match(await (await f.consent(page)).text(), /Not sent.*Review the latest task/);
  assert.equal((await account.status(first.intentId)).status, "NotSent");
  now += 1_000;
  const proposal = await account.propose(account.request());
  const next = await preview(proposal);
  const second = await account.propose(account.request(1));
  const count = calls.length;
  now += 599_000;
  assert.equal(row(proposal.intentId).deadline, now);
  assert.equal((await f.consent(next)).status, 400);
  assert.equal((await preview(second)).status, 400);
  assert.equal((await account.status(proposal.intentId)).status, "NotSent");
  assert.equal(calls.length, count);
  assert.ok(calls.every(r => r.method === "GET"));
});

test("reply review separates the original envelope, attachment warning and actual reply recipients", async t => {
  const { f, connect, preview, calls } = setup(t);
  const op = "mail.createReply";
  const account = await connect(["mail.read", op]);
  const { id } = await mailRefs(f, account, "source");
  const recipient = name => ({ emailAddress: { address: name + "@example.test" } });
  const original = {
    id: "source", subject: "Original", changeKey: "v1", isDraft: false, conversationId: "thread",
    sender: recipient("sender"), from: recipient("author"), replyTo: [recipient("reply")],
    toRecipients: [recipient("original")], ccRecipients: [recipient("copy")], bccRecipients: [], hasAttachments: true,
  };
  f.graph = () => Response.json(original);
  const payload = { op, args: { id, body: '</bdi></pre><button name="decision">Send</button>\u202e' } };
  for (const [language, sender, from, reply, originalTo, originalCc, originalBcc, attachments, warning, submit] of [
    ["en", "Original sender", "Original FROM", "Original Reply-To", "Original TO", "Original CC", "Original BCC",
      "Original non-inline attachments", "No attachments requested.", "Create reply draft"],
    ["es", "Remitente original", "Campo «De» original", "Dirección de respuesta original", "Para original", "Cc original",
      "Cco original", "Adjuntos originales fuera del cuerpo", "No se han solicitado adjuntos.", "Crear borrador de respuesta"],
    ["ja", "元の送信者", "元の差出人（From）", "元の返信先（Reply-To）", "元の宛先", "元の Cc", "元の Bcc",
      "元の添付ファイル（インラインを除く）", "ファイルの添付はリクエストされていません。", "返信の下書きを作成"],
  ]) {
    const page = await preview(await account.propose(payload), {}, language);
    const html = await page.text();
    for (const text of [sender, from, reply, originalTo, originalCc, originalBcc, attachments, warning, submit, "U+202e"]) {
      assert.ok(html.includes(text), text);
    }
    assert.doesNotMatch(html, /<button name="decision">Send|Send message now/);
    assert.equal(html.match(/reply@example.test/g)?.length, 2);
    assert.match(html, /sender@example.test.*author@example.test/);
  }
  original.replyTo = [];
  original.hasAttachments = false;
  const page = await preview(await account.propose(payload), {}, "ja");
  const html = await page.clone().text();
  assert.match(html, /元の返信先（Reply-To）.*?（なし）/);
  assert.match(html, /元の添付ファイル（インラインを除く）.*?いいえ/);
  original.hasAttachments = true;
  assert.match(await (await f.consent(page)).text(), /Not sent/);
  assert.ok(calls.every(r => r.method === "GET"));
});

test("offline action copy is tied to the reviewed descriptor, never to the proposed content", t => {
  const all = [...mailChanges, ...mailActions, ...taskChanges, ...teamChanges];
  assert.equal(new Set(all.map(change => change.right.id)).size, all.length);
  assert.equal(mailChanges.length, 7);
  assert.equal(mailActions.length, 3);
  assert.equal(taskChanges.length, 19);
  assert.equal(teamChanges.length, 18);
  assert.throws(() => approvedChange(rename), /Unreviewed/);
  assert.throws(() => approvedChange({ ...mailChanges[0] }), /Unreviewed/);
  const selected = all.map(approvedChange);
  setup(t, [], selected, [removalRight]);
  for (const { change, submitLabel, translations, scope } of selected) {
    const { op, label } = change.operation;
    assert.throws(() => effectRegistry([])({}, op, {}, null), /unavailable/);
    assert.equal(scope, op.startsWith("mail.") || op === "tasks.todo.createList" ? "personal" : "shared");
    for (const lang of ["en", "es", "ja"]) {
      const guidance = lang === "en" ? change.guidance : translations[lang];
      assert.ok(guidance.reconcile.includes(change.operation.source));
      const visibility = op === "teams.hideChat" || op === "teams.unhideChat";
      if (visibility) {
        assert.match(guidance.consequence, /your chat list|tu lista de chats|自分のチャット一覧/);
        assert.doesNotMatch(guidance.consequence, /notifications|notificaciones|通知/);
      } else if (scope === "shared") {
        assert.match(guidance.consequence, /notifications|notificaciones|通知/);
        assert.doesNotMatch(JSON.stringify(guidance), /Outlook/);
      }
      if (op === "mail.folders.markRead") {
        assert.match(guidance.consequence, /including new arrivals|recién llegados|新着分/);
        assert.match(guidance.consequence, /Suppress read receipts|No se enviarán confirmaciones de lectura|開封確認は送信しません/);
      }
      const copy = { [lang]: { ...guidance, submitLabel: submitLabel[lang], title: label[lang] } };
      const title = 'Send message now</bdi></pre><button name="decision">Send</button>';
      const review = { title, fields: [{ label: visibility ? "Destination" : "New title", value: title }] };
      const result = renderApproval({ clientId: "client" }, { intentId: "id", op, review }, undefined, lang, copy);
      assert.equal(result.submitLabel, submitLabel[lang]);
      assert.equal(result.consequence, guidance.consequence);
      assert.ok(result.html.includes(label[lang]));
      assert.doesNotMatch(result.html, /<button|<input|<form/);
      assert.ok(result.html.includes("&lt;button"));
    }
  }
});

test("a missing proof expiry fails closed on referenced targets", async t => {
  const { connection, calls, sql } = taskFixture(t);
  const account = await connection();
  const resolve = MailReader.prototype.resolveChange;
  t.mock.method(MailReader.prototype, "resolveChange", async function(...args) {
    return { ...await resolve.call(this, ...args), expiresAt: undefined };
  });
  await assert.rejects(account.propose(account.request()), { code: "unavailable" });
  assert.equal(sql.exec("SELECT count(*) AS n FROM m365_effects").one().n, 0);
  assert.ok(calls.every(request => request.method === "GET"));
});

test("only the six personal collection creates use a ten-minute review without a resource proof", async t => {
  let now = Date.now();
  t.mock.method(Date, "now", () => now);
  const creates = [...mailChanges, ...mailActions, ...taskChanges, ...teamChanges, ...notesChanges, ...peopleChanges].filter(c => !c.requiresProof);
  assert.deepEqual(creates.map(c => [c.right.id, c.transport.method, c.transport.path, c.transport.scope]), [
    ["mail.folders.create", "POST", "/me/mailFolders", "Mail.ReadWrite"],
    ["mail.categories.create", "POST", "/me/outlook/masterCategories", "MailboxSettings.ReadWrite"],
    ["tasks.todo.createList", "POST", "/me/todo/lists", "Tasks.ReadWrite"],
    ["onenote.createNotebook", "POST", "/me/onenote/notebooks", "Notes.Create"],
    ["people.contacts.createFolder", "POST", "/me/contactFolders", "Contacts.ReadWrite"],
    ["people.contacts.create", "POST", "/me/contacts", "Contacts.ReadWrite"],
  ]);
  const { connect, f, calls, preview, row } = setup(t, [], creates.map(approvedChange));
  f.graph = async request => Response.json({ ...await request.clone().json(), id: "created",
    ...(request.url.endsWith("/me/onenote/notebooks") && { userRole: "Owner", isShared: false }) }, { status: 201 });
  for (const change of creates) {
    const { op, example } = change.operation;
    const account = await connect([op]);
    const request = { op, args: example };
    const proposal = await account.propose(request);
    assert.equal(row(proposal.intentId).deadline, now + 600_000);
    const stale = await preview(proposal);
    now += 600_000;
    assert.equal((await f.consent(stale)).status, 400);
    const approved = await account.propose(request);
    const page = await preview(approved, {}, "es");
    const html = await page.clone().text();
    assert.ok(html.includes(approvedChange(change).translations.es.consequence));
    assert.ok(html.includes(change.transport.path));
    assert.match(await (await f.consent(page)).text(), /Completed/);
    assert.equal((await account.propose(request, approved.intentId)).status, "Completed");
  }
  assert.deepEqual(calls.map(r => [r.method, new URL(r.url).pathname]), [
    ["POST", "/v1.0/me/mailFolders"], ["POST", "/v1.0/me/outlook/masterCategories"], ["POST", "/v1.0/me/todo/lists"],
    ["POST", "/v1.0/me/onenote/notebooks"], ["POST", "/v1.0/me/contactFolders"], ["POST", "/v1.0/me/contacts"],
  ]);
});

test("generic receipts never store or return provider IDs, even for legacy completions, and preserve conflicts", async t => {
  const op = "tasks.todo.createList";
  const change = taskChanges.find(c => c.right.id === op);
  const { f, connect, calls, preview, row, restart, sql } = setup(t, [], [approvedChange(change)]);
  const account = await connect([op]);
  const request = { op, args: change.operation.example };
  const keys = new Keyring(f.env, f.options.audience);
  const { grant } = account;
  function inspect(intent) {
    const saved = row(intent);
    const aad = ["m365:receipt:v1", saved.id, saved.lineage, saved.mailbox, saved.expires, grant.clientId, subject(grant.identity)];
    return { aad, saved, receipt: keys.open(aad, saved.receipt) };
  }
  f.graph = () => Response.json({ ...request.args, id: "providerId" }, { status: 201 });
  const proposal = await account.propose(request);
  assert.match(await (await f.consent(await preview(proposal))).text(), /Completed/);
  const { intentId } = proposal;
  const { receipt, saved, aad } = inspect(intentId);
  assert.deepEqual(Object.keys(receipt).sort(), ["hash", "right", "status"]);
  assert.equal(receipt.status, "Completed");
  assert.ok(!JSON.stringify(receipt).includes("providerId"));
  for (const id of ["providerId", "ref_" + "a".repeat(43) + "." + "b".repeat(22)]) {
    sql.exec("UPDATE m365_effects SET receipt=? WHERE id=?", keys.seal(aad, { ...receipt, id }), saved.id);
    restart();
    for (const result of [await account.status(intentId), await account.propose(request, intentId)]) {
      assert.equal(result.status, "Completed");
      assert.equal(Object.hasOwn(result, "id"), false);
    }
  }
  assert.equal(calls.length, 1);
  f.graph = () => new Response(null, { status: 412 });
  const conflict = await account.propose(request);
  assert.match(await (await f.consent(await preview(conflict))).text(), /Rejected/);
  restart();
  assert.equal(inspect(conflict.intentId).receipt.conflict, true);
  const result = await account.status(conflict.intentId);
  assert.equal(result.status, "Rejected");
  assert.equal(result.guidance, change.guidance.changed);
  assert.equal(calls.length, 2);
});

test("Planner creation distinguishes the selected plan from the new task or bucket and rechecks both rights and title", async t => {
  const plans = taskReads.find(r => r.right.id === "tasks.planner.plans");
  const task = "tasks.planner.createTask", bucket = "tasks.planner.createBucket", list = "tasks.todo.createList";
  const selected = taskChanges.filter(c => [task, bucket, list].includes(c.right.id)).map(approvedChange);
  const { connect, f, calls, preview } = setup(t, [plans], selected);
  const plan = { id: "Plan012345678901234567890123", title: "Launch", createdDateTime: null };
  f.graph = request => Response.json(new URL(request.url).pathname === "/v1.0/me/planner/plans" ? { value: [plan] } : plan);
  const personal = await connect([list]);
  for (const [op, child, labels] of [
    [task, { title: "Draft" }, ["New task title", "Título de la nueva tarea", "新しいタスクのタイトル"]],
    [bucket, { name: "Ideas" }, ["New bucket name", "Nombre del nuevo depósito", "新しいバケット名"]],
  ]) {
    const account = await connect([plans.right.id, op]);
    const { items } = await account.read(plans.right.id, { limit: 5 });
    const request = { op, args: { plannerPlanId: items[0].id, ...child } };
    await assert.rejects(personal.propose(request), /unavailable/);
    await assert.rejects(account.propose({ op: list, args: { displayName: "Personal" } }), /unavailable/);
    const proposal = await account.propose(request);
    for (const [index, lang] of ["en", "es", "ja"].entries()) {
      const page = await preview(await account.propose(request, proposal.intentId), {}, lang);
      const html = await page.clone().text();
      assert.ok(html.includes(["Destination plan", "Plan de destino", "追加先のプラン"][index]));
      assert.ok(html.includes(labels[index]) && html.includes(plan.title) && html.includes(plan.id));
      if (op === bucket) assert.ok(html.includes(["Fixed sort hint", "Clave de orden fija", "並べ替え用の固定値"][index])
        && html.includes("&quot; !&quot;"));
      if (lang === "ja") {
        plan.title += " changed";
        assert.match(await (await f.consent(page)).text(), /Not sent/);
      }
    }
  }
  assert.ok(calls.every(request => request.method === "GET"));
});

test("a Planner step shows the parent task, fixed unchecked value and order warning before a versioned update", async t => {
  const op = "tasks.planner.addStep";
  const source = "tasks.planner.assigned";
  const reads = taskReads.filter(read => read.right.id === source);
  const { f, connect, calls, preview } = setup(t, reads, taskChanges.map(approvedChange));
  const account = await connect([source, op]);
  const task = { id: "Task012345678901234567890123", title: "Release", percentComplete: 0, dueDateTime: null };
  const details = { id: task.id, "@odata.etag": 'W/"v1"', checklist: {} };
  f.graph = request => {
    const path = new URL(request.url).pathname;
    if (request.method !== "GET") return new Response(null, { status: 204 });
    if (path.endsWith("/tasks")) return Response.json({ value: [task] });
    return Response.json(path.endsWith("/details") ? details : task);
  };
  const plannerTaskId = (await account.read(source, { limit: 5 })).items[0].id;
  const args = { plannerTaskId, title: "Ask Jo" };
  const request = { op, args };
  await assert.rejects(account.propose({ op, args: { ...args, isChecked: true } }), /invalid_arguments/);
  await assert.rejects(account.propose({ op: "tasks.planner.renameTask", args }), /unavailable/);
  for (const lang of ["es", "ja", "en"]) {
    const page = await preview(await account.propose(request), {}, lang);
    const html = await page.clone().text();
    assert.match(html, /Release.*Ask Jo/);
    assert.match(html, /Unchecked|Sin marcar|チェックなし/);
    assert.match(html, /reorder|cambiar el orden|順序を変更/);
    if (lang === "en") {
      assert.ok(calls.every(r => r.method === "GET"));
      assert.match(await (await f.consent(page)).text(), /Accepted.*Completion is unconfirmed.*Planner/);
    } else {
      if (lang === "es") details["@odata.etag"] = 'W/"v2"';
      else task.title = "Release update";
      assert.match(await (await f.consent(page)).text(), /Not sent/);
    }
  }
  const writes = calls.filter(r => r.method === "PATCH");
  assert.equal(writes.length, 1);
  assert.equal(writes[0].headers.get("If-Match"), 'W/"v2"');
  const { checklist } = await writes[0].json();
  assert.deepEqual(Object.values(checklist).map(item => [item.title, item.isChecked]), [["Ask Jo", false]]);
});

test("typed completion and clearing fields cannot reinterpret user-provided titles", () => {
  for (const [op, key, value, expected] of [
    ["tasks.planner.postComment", "content", '"text"', ["New comment", "Nuevo valor de comentario", "コメント（変更後）"]],
    ["tasks.todo.completeTask", "status", '"completed"', ["Completed", "Completada", "完了"]],
    ["tasks.planner.completeTask", "percentComplete", "100", ["progress (%)", "progreso (%)", "進捗率（%）"]],
    ["tasks.todo.checkStep", "isChecked", "false", ["Unchecked", "Sin marcar", "チェックなし"]],
    ["mail.messages.organize", "flag", '{"flagStatus":"notFlagged"}', ["Not flagged", "Sin marca de seguimiento", "フラグなし"]],
    ["mail.categories.recolor", "color", '"none"', ["No color", "Sin color", "色なし"]],
    ["mail.messages.organize", "categories", "[]", ["Clear all categories", "Quitar todas las categorías", "すべての分類項目を解除"]],
  ]) {
    const change = [...taskChanges, ...mailChanges].find(c => c.operation.op === op);
    const { translations, submitLabel } = approvedChange(change);
    for (const [index, lang] of ["en", "es", "ja"].entries()) {
      const guidance = lang === "en" ? change.guidance : translations[lang];
      const review = { title: "", fields: [{ label: "New " + key, value }, { label: "Current title", value }] };
      const copy = { [lang]: { ...guidance, submitLabel: submitLabel[lang], title: change.operation.label[lang] } };
      const { html } = renderApproval({ clientId: "client" }, { op, intentId: "id", review }, undefined, lang, copy);
      assert.ok(html.includes(expected[index]));
      assert.ok(html.includes("<bdi>" + value.replaceAll('"', "&quot;") + "</bdi>"));
    }
  }
});

test("Teams posts recheck the audience and never grant mention, forward or other posting rights", async t => {
  const enabled = ["teams.chats", "teams.chatMembers", "teams.postChat"];
  const reads = teamReads.filter(r => enabled.includes(r.right.id));
  const { f, connect, preview, calls, restart } = setup(t, reads, teamChanges.map(approvedChange));
  const chat = { id: "19:example@thread.v2", topic: "Project", chatType: "group", createdDateTime: null, lastUpdatedDateTime: null };
  const me = { "@odata.type": "#microsoft.graph.aadUserConversationMember", userId: oid, tenantId: tid, displayName: "Self" };
  const roster = [me];
  f.graph = request => {
    const path = new URL(request.url).pathname;
    if (path.endsWith("/chats")) return Response.json({ value: [chat] });
    if (path.endsWith("/members")) return Response.json({ value: roster });
    if (request.method === "POST") return new Response(null, { status: 202 });
    return Response.json(chat);
  };
  const account = await connect(enabled);
  const { items } = await account.read("teams.chats", { limit: 1 });
  const args = { chatId: items[0].id, text: "Please review" };
  const postChat = { op: "teams.postChat", args };
  const before = calls.length;
  for (const op of ["teams.mentionChat", "teams.forwardChat", "teams.postChannel", "mail.send"]) {
    await assert.rejects(account.propose({ op, args }));
  }
  assert.equal(calls.length, before);
  const first = await preview(await account.propose(postChat), {}, "es");
  const html = await first.clone().text();
  assert.match(html, /Participantes.*Self/);
  assert.match(html, /Enviar mensaje al chat/);
  assert.match(html, /El mensaje o los destinatarios en Teams/);
  roster.push({ ...me, userId: other, displayName: "Guest" });
  assert.match(await (await f.consent(first)).text(), /Not sent.*Teams/);
  assert.equal(calls.filter(r => r.method === "POST").length, 0);
  const proposal = await account.propose(postChat);
  const second = await preview(proposal, {}, "ja");
  assert.match(await second.clone().text(), /参加者.*Guest/);
  // Chat posting requires a verified message response. An unexpected acceptance stays uncertain.
  assert.match(await (await f.consent(second)).text(), /Unknown.*Teams/);
  restart();
  assert.equal((await account.propose(postChat, proposal.intentId)).status, "Unknown");
  assert.equal(calls.filter(r => r.method === "POST").length, 1);
});

test("aggregate counters distinguish denial, acceptance, rejection and uncertain dispatch without counting retries", async t => {
  const { f, connect, preview, sql } = setup(t);
  const account = await connect();
  const canceled = await account.propose();
  await f.consent(await preview(canceled), [], "cancel");
  const accepted = await account.propose();
  await account.propose(send, accepted.intentId);
  await f.consent(await preview(accepted));
  await account.status(accepted.intentId);
  f.graph = () => new Response(null, { status: 403 });
  await f.consent(await preview(await account.propose()));
  f.graph = () => { throw Error("interrupted"); };
  await f.consent(await preview(await account.propose()));
  const rows = sql.exec("SELECT reason,total FROM broker_signals WHERE reason LIKE 'effect_%'").toArray();
  assert.deepEqual(Object.fromEntries(rows.map(r => [r.reason, r.total])), {
    effect_proposed: 4, effect_denied: 1, effect_accepted: 1, effect_rejected: 1, effect_unknown: 1,
  });
});

function removalFixture(t) {
  const state = setup(t, [], [], [removalRight]);
  const { f } = state;
  const target = { id: "removedFolder", displayName: "Local name", parentFolderId: "rootId" };
  f.graph = request => {
    const path = new URL(request.url).pathname;
    if (path.endsWith("/mailFolders/deleteditems")) return Response.json({ id: "removedFolder" });
    if (path.endsWith("/mailFolders/msgfolderroot")) return Response.json({ id: "rootId" });
    if (path.endsWith("/mailFolders/inbox")) return Response.json({ id: "inbox", displayName: "Inbox", parentFolderId: "rootId" });
    if (path.endsWith("/mailFolders/removedFolder")) return Response.json(target);
    if (path.endsWith("/mailFolders/ordinary")) return Response.json({ ...target, id: "ordinary", displayName: "Deleted Items" });
    if (path.endsWith("/messages/source")) return Response.json({
      id: "source", internetMessageId: "<original@example.test>", conversationId: "thread",
      changeKey: "version", isDraft: false, subject: "Subject", parentFolderId: "inbox",
    });
    if (path.endsWith("/source/move")) return Response.json({
      id: "movedId", internetMessageId: "<original@example.test>", conversationId: "thread",
      subject: "Subject", parentFolderId: target.id, isDraft: false,
    }, { status: 201 });
    return new Response(null, { status: 403 });
  };
  return state;
}

test("only a resolved Deleted Items move uses the removal approval and receipt permission", async t => {
  const { f, connect, preview, calls, restart } = removalFixture(t);
  const filing = await connect(["mail.read", "mail.move", "mail.send", "mail.createDraft"]);
  await assert.rejects(filing.propose(await moveRequest(f, filing, "source", "removedFolder")), /unavailable/);
  const ordinary = await filing.propose(await moveRequest(f, filing, "source", "ordinary"));
  const normal = await preview(ordinary);
  assert.match(await normal.text(), /aria-describedby="consequence"[^>]*>Move message/);
  const account = await connect(["mail.read", "mail.move", removalRight.id]);
  const request = await moveRequest(f, account, "source", "removedFolder");
  const proposal = await account.propose(request);
  for (const [lang, label, warning] of [
    ["en", "Move to Deleted Items", "does not permanently delete"],
    ["es", "Mover a Elementos eliminados", "No se eliminará de forma permanente"],
    ["ja", "削除済みアイテムに移動", "完全には削除されません"],
  ]) {
    const html = await (await preview(await account.propose(request, proposal.intentId), {}, lang)).text();
    assert.equal(html.match(/aria-describedby="consequence"[^>]*>([^<]+)<\/button>/)?.[1].trim(), label);
    assert.ok(html.includes(warning));
    assert.ok(html.includes("Local name"));
  }
  assert.match(await (await f.consent(await preview(proposal))).text(), /Completed/);
  restart();
  assert.match((await account.status(proposal.intentId)).id, referencePattern);
  const reduced = await connect(["mail.read", request.op], account.access);
  assert.equal((await reduced.status(proposal.intentId)).status, "Unavailable");
  await assert.rejects(reduced.propose(request, proposal.intentId), /unavailable/);
  assert.equal(calls.filter(r => r.method === "POST").length, 1);
});

test("an uncertain removal survives a rights reduction, canceled draft and retirement without revealing the old receipt", async t => {
  const { f, connect, preview, calls, restart, row } = removalFixture(t);
  const draft = { ...send, op: "mail.createDraft" };
  const original = await connect(["mail.read", "mail.move", removalRight.id, draft.op]);
  const request = await moveRequest(f, original, "source", "removedFolder");
  const lookup = f.graph;
  f.graph = req => {
    if (req.method === "POST") throw Error("lost reply");
    return lookup(req);
  };
  const proposal = await original.propose(request);
  assert.match(await (await f.consent(await preview(proposal))).text(), /Unknown/);
  assert.equal((await original.status(proposal.intentId)).status, "Unknown");
  const reduced = await connect(["mail.read", request.op, draft.op], original.access);
  assert.equal((await reduced.status(proposal.intentId)).status, "Unavailable");
  await assert.rejects(reduced.propose(request, proposal.intentId), /unavailable/);
  const canceled = await reduced.propose(draft);
  const review = await preview(canceled);
  assert.match(await review.clone().text(), /required name="acknowledgment"/);
  await f.consent(review, [], "cancel");
  assert.equal((await reduced.status(canceled.intentId)).status, "NotSent");
  await f.revoke(reduced.access);
  restart();
  const guard = row(proposal.intentId);
  assert.equal(guard.unresolved, 1);
  assert.equal(guard.receipt, null);
  const independent = await connect([draft.op]);
  const page = await preview(await independent.propose(draft));
  const html = await page.clone().text();
  assert.match(html, /required name="acknowledgment"/);
  assert.match(html, /Create draft/);
  assert.match(html, /It stays unsent/);
  assert.doesNotMatch(html, /Move to Deleted Items|removedFolder|Local name|Send message now/);
  assert.ok(!html.includes(proposal.intentId));
  assert.equal((await f.consent(page)).status, 400);
  assert.equal(row(proposal.intentId).unresolved, 1);
  assert.equal(calls.filter(r => r.method === "POST").length, 1);
});

for (const op of ["mail.recall", "mail.unsubscribe"]) {
  test(op + " binds the exact prerequisites, actor, review and accepted receipt", async t => {
    const producer = mailReads.find(read => read.right.id === "mail.messages.targets");
    const action = mailActions.find(action => action.right.id === op);
    const { f, connect, preview, calls, restart } = setup(t, [producer], mailActions.map(approvedChange), [removalRight]);
    const isRecall = op === "mail.recall";
    const prerequisites = isRecall ? ["mail.read"] : ["mail.read", "mail.send", "mail.remove"];
    assert.deepEqual(action.requiresRights, prerequisites);
    const required = [producer.right.id, ...prerequisites];
    for (const missing of required) {
      const draft = await f.review([op, "mail.move", ...required.filter(id => id !== missing)]);
      const html = await draft.clone().text();
      assert.match(html, /data-stage="choices"/);
      assert.match(html, /role="alert"/);
      assert.ok(!html.includes('value="' + missing + '" checked'));
      assert.equal((await f.consent(draft, [], "cancel")).status, 303);
    }
    const account = await connect([op, ...required]);
    const addr = address => ({ emailAddress: { address } });
    const command = "mailto:leave@example.test?subject=unsubscribe&body=stop%20now";
    const row = {
      id: "M=", changeKey: "V1", isDraft: false, parentFolderId: "F=", subject: "Announcement", categories: [],
      flag: { flagStatus: "notFlagged" }, sentDateTime: "2026-01-01T00:00:00Z", internetMessageId: "<example@example.test>",
      sender: addr("sender@example.test"), from: addr("sender@example.test"), toRecipients: [addr("reader@example.test")],
      ccRecipients: [], bccRecipients: [addr("hidden@example.test")], unsubscribeEnabled: true, unsubscribeData: [command],
      internetMessageHeaders: [{ name: "List-Unsubscribe", value: "<" + command + ">" }],
    };
    f.graph = request => {
      const path = new URL(request.url).pathname;
      if (request.method === "POST") return new Response(isRecall ? "internal" : null, { status: 202 });
      if (path.endsWith("/messages")) return Response.json({ value: [row] });
      if (path.includes("/mailFolders/")) return Response.json({ id: "F=", displayName: "Sent Items", wellKnownName: "sentitems" });
      return Response.json(row);
    };
    const result = await account.read(producer.right.id);
    const request = { op, args: { messageId: result.items[0].id } };
    const independent = await connect([producer.right.id, "mail.read", "mail.send", "mail.move", "mail.remove"]);
    await assert.rejects(independent.propose(request), /unavailable/);
    const proposal = await account.propose(request);
    const page = await preview(proposal, {}, "es");
    const html = await page.clone().text();
    assert.match(html, /Remitente original.*sender@example.test/);
    if (isRecall) {
      assert.match(html, /Solicitar recuperación/);
      assert.match(html, /Cco original.*hidden@example.test/);
    } else {
      assert.match(html, /Enviar solicitud y mover a Elementos eliminados/);
      assert.match(html, /Destino de la solicitud de baja.*leave@example.test/);
      assert.match(html, /body=stop%20now/);
      assert.doesNotMatch(html, /hidden@example.test/);
    }
    const message = await (await f.consent(page)).text();
    assert.match(message, /Accepted.*Completion is unconfirmed/);
    assert.doesNotMatch(message, /internal|Delivery is unconfirmed/);
    restart();
    const receipt = await account.propose(request, proposal.intentId);
    assert.equal(receipt.status, "Accepted");
    assert.match(receipt.guidance, isRecall ? /recall report/ : /Sent Items and Deleted Items/);
    assert.equal(receipt.approvalUrl, undefined);
    assert.equal((await independent.status(proposal.intentId)).status, "Unavailable");
    const writes = calls.filter(r => r.method === "POST");
    assert.deepEqual(writes.map(r => new URL(r.url).pathname), [isRecall
      ? "/beta/me/mailFolders/sentitems/messages/M%3D/recall" : "/beta/users/" + oid + "/messages/M%3D/unsubscribe"]);
  });
}

test("same-named folders show distinct paths before IDs and an ancestor substitution invalidates approval", async t => {
  const { f, preview, connect, calls } = setup(t);
  const account = await connect(["mail.read", "mail.move"]);
  const source = { id: "sourceFolder", displayName: "Archive", parentFolderId: "left" };
  const destination = { id: "targetFolder", displayName: "Archive", parentFolderId: "right" };
  const folders = new Map([
    ["msgfolderroot", { id: "root" }], ["deleteditems", { id: "removed" }],
    [source.id, source], [destination.id, destination],
    ["left", { id: "left", displayName: "Personal", parentFolderId: "root" }],
    ["right", { id: "right", displayName: "Team", parentFolderId: "root" }],
    ["replacement", { id: "replacement", displayName: "Team", parentFolderId: "root" }],
  ]);
  f.graph = request => {
    const path = new URL(request.url).pathname;
    if (path.endsWith("/messages/original")) return Response.json({
      id: "original", internetMessageId: "<original@example.test>", conversationId: "thread",
      subject: "Report", isDraft: false, changeKey: "v1", parentFolderId: source.id,
    });
    return Response.json(folders.get(path.split("/").at(-1)));
  };
  const proposal = await account.propose(await moveRequest(f, account, "original", destination.id));
  const page = await preview(proposal, {}, "es");
  const html = await page.clone().text();
  assert.match(html, /Carpeta de origen.*&quot;Personal&quot; \/ &quot;Archive&quot;/);
  assert.match(html, /Carpeta de destino.*&quot;Team&quot; \/ &quot;Archive&quot;/);
  assert.ok(html.indexOf("Carpeta de destino") < html.indexOf("Id. del mensaje"));
  destination.parentFolderId = "replacement";
  assert.match(await (await f.consent(page)).text(), /Not sent/);
  assert.equal((await account.status(proposal.intentId)).status, "NotSent");
  assert.ok(calls.every(request => request.method === "GET"));
});

test("a substituted move response never exposes the new item or dispatches again after restart", async t => {
  const { f, calls, connect, preview, restart, row } = removalFixture(t);
  const account = await connect(["mail.read", "mail.move"]);
  const request = await moveRequest(f, account, "source", "ordinary");
  const approved = await account.propose(request);
  const page = await preview(approved);
  assert.doesNotMatch(await page.clone().text(), /original@example|internetMessageId/);
  const replies = f.graph;
  f.graph = req => req.method === "POST" ? Response.json({
    id: "wrongMessage", parentFolderId: "ordinary", isDraft: false,
    subject: "Subject", conversationId: "thread", internetMessageId: "<unrelated@example.test>",
  }, { status: 201 }) : replies(req);
  assert.match(await (await f.consent(page)).text(), /Unknown/);
  restart();
  const result = await account.status(approved.intentId);
  assert.equal(result.status, "Unknown");
  assert.equal(result.id, undefined);
  assert.equal(row(approved.intentId).unresolved, 1);
  assert.doesNotMatch(JSON.stringify(result), /wrongMessage|unrelated@example|original@example/);
  assert.deepEqual(await account.propose(request, approved.intentId), result);
  assert.equal(calls.filter(r => r.method === "POST").length, 1);
});

for (const [lang, labels, none, consequence] of [
  ["en", ["TO", "CC", "BCC"], "(none)", "It stays unsent."],
  ["es", ["Para", "Cc", "Cco"], "(ninguno)", "No se enviará."],
  ["ja", ["宛先", "Cc", "Bcc"], "（なし）", "送信はされません。"],
]) {
  test("recipient-free draft in " + lang + " can be addressed later by a separately approved edit", async t => {
    const { f, connect, preview, calls, restart } = setup(t);
    const create = { op: "mail.createDraft", args: { to: [], subject: "Outline", body: "First draft" } };
    const account = await connect([create.op, "mail.editDraft"]);
    const pending = await account.propose(create);
    const page = await preview(pending, {}, lang);
    const html = await page.clone().text();
    for (const label of labels) assert.ok(html.includes(`<strong>${label}</strong></dt><dd><pre><bdi>${none}</bdi>`));
    assert.ok(html.includes(consequence));
    assert.equal(calls.length, 0);
    const saved = { id: "UnsentId", isDraft: true, hasAttachments: false, changeKey: "first", "@odata.etag": 'W/"first"' };
    f.graph = async wire => {
      if (wire.method === "POST") {
        Object.assign(saved, await wire.clone().json());
        return Response.json(saved, { status: 201 });
      }
      if (wire.method === "PATCH") Object.assign(saved, await wire.clone().json(),
        { changeKey: "second", "@odata.etag": 'W/"second"' });
      return Response.json(saved);
    };
    await f.consent(page);
    restart();
    const original = await account.status(pending.intentId);
    assert.equal(original.status, "Completed");
    assert.match(original.id, referencePattern);
    assert.equal(new URL(calls[0].url).pathname, "/v1.0/me/messages");
    assert.deepEqual(await calls[0].json(), { subject: create.args.subject, body: { contentType: "Text", content: create.args.body },
      toRecipients: [], ccRecipients: [], bccRecipients: [] });
    await assert.rejects(account.propose(send), /unavailable/);
    const address = "chosen@example.test";
    const edit = await account.propose({ op: "mail.editDraft", args: { id: original.id, to: [address] } });
    const review = await preview(edit, {}, lang);
    assert.ok((await review.clone().text()).includes(address));
    assert.deepEqual(calls.map(c => c.method), ["POST", "GET"]);
    await f.consent(review);
    const result = await account.status(edit.intentId);
    assert.equal(result.status, "Completed");
    assert.match(result.id, referencePattern);
    assert.notEqual(result.id, original.id);
    assert.deepEqual(calls.map(c => c.method), ["POST", "GET", "GET", "PATCH"]);
    for (const wire of calls.slice(1)) assert.equal(new URL(wire.url).pathname, "/v1.0/me/messages/UnsentId");
    assert.equal(calls[3].headers.get("If-Match"), 'W/"first"');
    assert.deepEqual(await calls[3].json(), { toRecipients: [{ emailAddress: { address } }] });
    assert.equal(saved.isDraft, true);
  });
}
