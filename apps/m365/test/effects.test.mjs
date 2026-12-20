import assert from "node:assert/strict";
import { test } from "node:test";
import { digest } from "@m365mcp/broker/src/clients.ts";
import { Keyring } from "@m365mcp/broker/src/state.ts";
import { cookie, csrf, fixture, issuer, other, post, tid } from "@m365mcp/broker/test/flow.mjs";
import { baseScopes, rights, delegatedScopes } from "@m365mcp/graph/src/catalog.ts";
import { effectRoutes } from "@m365mcp/graph/src/mail-effects.ts";
import { MailReader } from "@m365mcp/graph/src/transport.ts";
import { effects, newIntentId } from "../src/effects.ts";

const send = { op: "mail.send", args: {
  to: ["recipient@example.test"], bcc: ["hidden@example.test"], subject: "Private subject",
  body: '</pre><img src="https://example.test"><script>bad()</script>',
} };
const accepted = () => new Response(null, { status: 202 });

function setup(t) {
  const f = fixture(t);
  const { sql, db } = f.db;
  t.after(() => db.close());
  Object.assign(f.options, { rights, baseScopes, audience: "https://graph.microsoft.com" });
  Object.assign(f.tenant, { rights: rights.map(r => r.id), reviewed: delegatedScopes, approved: delegatedScopes });
  const calls = [];
  const login = f.upstream.fetch;
  f.graph = accepted;
  f.upstream.fetch = request => {
    if (new URL(request.url).origin === f.options.audience) {
      calls.push(request);
      return f.graph(request);
    }
    return login(request);
  };
  function restart() {
    const mail = new MailReader(() => assert.fail("unexpected cursor"), sql);
    const ledger = effects(sql, new Keyring(f.env, f.options.audience), mail);
    Object.assign(f.options, ledger);
    f.restart();
    return ledger;
  }
  const ledger = restart();
  async function connect(selected = [send.op], prior) {
    const { access_token: access } = await f.connect(selected, prior);
    let grant;
    f.options.handle = async (_, live) => {
      grant = live;
      return new Response(null);
    };
    assert.equal((await f.call(access)).status, 200);
    return {
      access, grant,
      propose: (request = send, intentId = newIntentId()) =>
        f.options.propose(grant, { ...request, intentId, rev: grant.rev }),
      status: id => f.options.status(grant, id),
    };
  }
  async function preview({ approvalUrl }, claims, language) {
    const first = await f.broker.fetch(new Request(approvalUrl));
    assert.equal(first.status, 200);
    assert.ok(!(await first.clone().text()).includes(send.args.subject));
    const callback = f.callback(await f.consent(first), claims);
    if (language) callback.headers.set("Accept-Language", language);
    return f.broker.fetch(callback);
  }
  function row(id) {
    return sql.exec("SELECT * FROM m365_effects WHERE id=?", digest(id)).one();
  }
  return { f, connect, preview, calls, row, sql, restart, ledger };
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
  assert.equal((await account.propose(send, intentId)).status, "Accepted");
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
    const { f, connect, calls, preview, row } = setup(t);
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
  });
}

test("reviewed draft edits serialize across connections and competing edits need a fresh diff", async t => {
  const { f, connect, preview, calls } = setup(t);
  const op = "mail.editDraft";
  const edit = { op, args: { id: "draftId", subject: "New subject" } };
  const first = await connect([op]);
  const second = await connect([op]);
  const draft = {
    id: "draftId", isDraft: true, changeKey: "v1", subject: "Draft",
    toRecipients: [{ emailAddress: { address: "original@example.test" } }], ccRecipients: [], bccRecipients: [],
  };
  const started = Promise.withResolvers();
  const resume = Promise.withResolvers();
  f.graph = async request => {
    if (request.method === "GET") return Response.json(draft);
    started.resolve();
    await resume.promise;
    Object.assign(draft, { changeKey: "v2", subject: edit.args.subject });
    return Response.json(draft);
  };
  const a = await first.propose(edit);
  const alternative = { op, args: { ...edit.args, subject: "Another subject" } };
  const b = await second.propose(alternative);
  const reviewA = await preview(a);
  const reviewB = await preview(b);
  const stale = await preview(await second.propose(alternative, b.intentId));
  assert.match(await reviewA.clone().text(), /Outlook.*save/i);
  const result = f.consent(reviewA);
  await started.promise;
  assert.equal((await f.consent(reviewB)).status, 400);
  resume.resolve();
  assert.equal((await result).status, 200);
  assert.equal((await first.status(a.intentId)).status, "Completed");
  assert.match(await (await f.consent(stale)).text(), /fresh review/);
  assert.equal((await second.status(b.intentId)).status, "NotSent");
  const patches = calls.filter(r => r.method === "PATCH");
  assert.equal(patches.length, 1);
  assert.deepEqual(await patches[0].json(), { subject: edit.args.subject });
  const updated = await preview(await second.propose(alternative));
  assert.match(await updated.text(), /New subject/);
});

test("successful move and rejected draft are separate receipts and cannot be substituted", async t => {
  const { f, connect, preview, calls, row, sql } = setup(t);
  const move = { op: "mail.move", args: { id: "source", destinationId: "destination" } };
  const create = { ...send, op: "mail.createDraft" };
  const account = await connect([move.op, create.op]);
  f.graph = request => {
    const path = new URL(request.url).pathname;
    if (path.endsWith("/mailFolders/destination")) return Response.json({ id: "destination", displayName: "Filed" });
    if (path.endsWith("/messages/source")) return Response.json({
      id: "source", changeKey: "version", isDraft: false, subject: "Subject", parentFolderId: "inbox",
    });
    if (path.endsWith("/source/move")) return Response.json({
      id: "movedId", parentFolderId: "destination", isDraft: false,
    }, { status: 201 });
    return new Response(null, { status: 403 });
  };
  const moved = await account.propose(move);
  await f.consent(await preview(moved));
  const draft = await account.propose(create);
  await f.consent(await preview(draft));
  const result = await account.status(moved.intentId);
  assert.equal(result.status, "Completed");
  assert.equal(result.id, "movedId");
  assert.equal((await account.status(draft.intentId)).status, "Rejected");
  assert.equal(calls.filter(r => r.method === "POST").length, 2);
  sql.exec("UPDATE m365_effects SET receipt=? WHERE id=?", row(moved.intentId).receipt, digest(draft.intentId));
  await assert.rejects(account.status(draft.intentId));
  assert.ok(!JSON.stringify(row(moved.intentId)).includes("movedId"));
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
