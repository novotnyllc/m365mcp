import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { actions } from "../../src/changes/mail-actions.ts";
import { rights } from "../../src/mail.ts";
import { effectRights, removalRight } from "../../src/mail-effect-contracts.ts";
import { reads } from "../../src/reads/mail.ts";
import { MailReader, type CursorStore, type GraphGrant } from "../../src/transport.ts";

const oid = "43a7ffe8-eba2-4b86-911d-287e55e1f8b8";
const tid = "e037379d-7f2e-491b-9f36-dc211cd0552b";
const command = "mailto:leave+abc@example.test?subject=unsubscribe&body=stop%20now";
const header = { name: "List-Unsubscribe", value: "<" + command + ">" };
const address = (value: string) => ({ emailAddress: { address: value } });
const row = {
  id: "M=", changeKey: "V1", isDraft: false, parentFolderId: "F=", subject: "Announcement", categories: [],
  flag: { flagStatus: "notFlagged" }, sentDateTime: "2026-01-01T00:00:00Z", internetMessageId: "<example@example.test>",
  sender: address("sender@example.test"), from: address("sender@example.test"), toRecipients: [address("reader@example.test")],
  ccRecipients: [], bccRecipients: [address("private@example.test")], unsubscribeEnabled: true, unsubscribeData: [command],
  internetMessageHeaders: [{ name: "X-Other", value: "PRIVATE" }, header], body: { content: "PRIVATE" },
};
const folder = { id: "F=", displayName: "Enviados", wellKnownName: "sentitems" };
const recall = "mail.recall";
const unsubscribe = "mail.unsubscribe";
const origin = "https://graph.microsoft.com/beta/";

async function fixture(t: TestContext, op: string) {
  const action = actions.find(a => a.operation.op === op);
  const producer = reads.find(a => a.operation.op === "mail.messages.targets");
  assert.ok(action && producer);
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const store = new Map<string, string>();
  const cursors: CursorStore = {
    async get(_, key) { return store.get(key); },
    async put(_, value, _expiry, check) {
      check();
      const key = crypto.randomUUID();
      store.set(key, value);
      return key;
    },
  };
  const reader = new MailReader(() => cursors, {
    exec(query, ...args) { return db.prepare(query).all(...args); },
  }, [producer]);
  const grant: GraphGrant = {
    identity: { tid, oid }, clientId: "client", lineage: "one", generation: 1, revision: 1, rev: "current",
    rights: [action.right, producer.right, ...rights, ...effectRights, removalRight], policyVersion: "p", recheck() {},
    async dispatch(_, prepare) { return prepare("synthetic")(); },
  };
  const calls: Request[] = [];
  const replies: Response[] = [];
  const original = { ...row };
  const parent = { ...folder };
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    if (new URL(request.url).pathname === "/beta/me/messages") return Response.json({ value: [row] });
    calls.push(request);
    if (request.method === "GET") return Response.json(request.url.includes("/mailFolders/") ? parent : original);
    const response = replies.shift();
    if (!response) throw Error("Lost reply");
    return response;
  });
  const ref = (await reader.read(grant, producer.right.id, {})).items[0]?.id;
  assert.match(String(ref), /^ref_/);
  const args = { messageId: ref };
  const plan = (input: unknown = args) => action.plan(grant, input, reader);
  return { plan, args, calls, replies, original, parent, grant, action, reader };
}

for (const op of [recall, unsubscribe]) {
  test(op + " binds authority and fresh review before a single bodyless POST and reports acceptance only", async t => {
    const { action, calls, grant, plan, args, replies } = await fixture(t, op);
    for (const extra of [{ messageId: "raw" }, { userId: oid }, { address: "other@example.test" }, { body: {} }, { confirm: true }]) {
      assert.throws(() => plan({ ...args, ...extra }), { code: "invalid_arguments" });
    }
    const all = grant.rights;
    for (const name of [op, ...action.requiresRights]) {
      grant.rights = all.filter(r => r.id !== name);
      assert.throws(() => plan(), { code: "unavailable" });
      grant.rights = all.map(r => r.id === name ? { ...r, revision: "old" } : r);
      assert.throws(() => plan(), { code: "unavailable" });
    }
    grant.rights = all;
    assert.equal(calls.length, 0);
    const initial = await plan().review();
    const fresh = plan();
    assert.deepEqual(await fresh.review(), initial);
    assert.ok(initial.expiresAt);
    const display = JSON.stringify(initial.fields);
    assert.doesNotMatch(display, /PRIVATE|ref_|43a7ffe8/);
    assert.match(display, /sender@example.test/);
    assert.ok(display.includes(op === recall ? "private@example.test" : command));
    if (op === recall) assert.match(display, /Enviados/);
    else assert.doesNotMatch(display, /private@example.test/);
    replies.push(new Response(op === recall ? "PRIVATE SERVER" : null, { status: 202 }));
    const send = fresh.prepare(initial, "synthetic");
    const pending = send();
    const request = calls.at(-1);
    assert.ok(request && request.method === "POST" && request.body === null);
    assert.equal(request.url, origin + (op === recall
      ? "me/mailFolders/sentitems/messages/M%3D/recall" : "users/" + oid + "/messages/M%3D/unsubscribe"));
    assert.equal(request.redirect, "manual");
    assert.deepEqual(await pending, { status: "Accepted" });
    assert.throws(() => fresh.prepare(initial, "synthetic"));
    await assert.rejects(send());
    assert.equal(calls.length, op === recall ? 5 : 3);
    assert.equal(calls.filter(r => r.method !== "GET").length, 1);
    assert.equal(new URL(calls[0]?.url ?? "").pathname, "/beta/me/messages/M%3D");
    if (op === recall) assert.equal(new URL(calls[1]?.url ?? "").pathname, "/beta/me/mailFolders/F%3D");
  });

  test(op + " refuses stale review, producer withdrawal, account changes and wrong message", async t => {
    const { original, plan, calls, grant } = await fixture(t, op);
    const current = plan();
    const previous = await current.review();
    original.changeKey = "V2";
    await current.review();
    assert.throws(() => current.prepare(previous, "synthetic"));
    original.id = "OTHER";
    await assert.rejects(plan().review());
    original.id = row.id;
    const next = plan();
    const send = next.prepare(await next.review(), "synthetic");
    const all = grant.rights;
    grant.rights = all.filter(r => r.id !== "mail.messages.targets");
    await assert.rejects(send(), { code: "unavailable" });
    grant.rights = all;
    grant.identity.oid = "a58da406-2540-4869-9fae-a06ca1812511";
    await assert.rejects(plan().review());
    assert.ok(calls.every(r => r.method === "GET"));
  });

  test(op + " never follows redirects, retries or treats an ambiguous outcome as completion", async t => {
    const { plan, calls, replies } = await fixture(t, op);
    replies.push(new Response(null, { status: 412 }), Response.redirect("https://example.test/"),
      new Response(null, { status: 204 }));
    for (const expected of [{ status: "Rejected", conflict: true }, ...Array(3).fill({ status: "Unknown" })]) {
      const step = plan();
      assert.deepEqual(await step.prepare(await step.review(), "synthetic")(), expected);
    }
    assert.equal(calls.filter(r => r.method === "POST").length, 4);
    assert.ok(calls.every(r => r.url.startsWith(origin)));
  });
}

test("recall rejects a draft, delegated sender, missing recipients or a lookalike Sent Items folder", async t => {
  const { original, parent, plan, calls } = await fixture(t, recall);
  for (const patch of [{ isDraft: true }, { sender: address("delegate@example.test") }, { toRecipients: [], bccRecipients: [] }]) {
    Object.assign(original, row, patch);
    await assert.rejects(plan().review());
  }
  Object.assign(original, row);
  Object.assign(parent, { displayName: "Sent Items", wellKnownName: null });
  await assert.rejects(plan().review());
  assert.ok(calls.every(r => r.method === "GET"));
});

test("unsubscribe rejects ambiguous, malformed, URL-based or hidden commands without following them", async t => {
  const { original, plan, calls } = await fixture(t, unsubscribe);
  for (const value of ["https://example.test/", "mailto:a@example.test,b@example.test", "mailto:a@example.test?bcc=b@example.test",
    "mailto:a@example.test?body=unsubscribe%0D%0ABcc:someone", "mailto:a@example.test?body=stop&body=other",
    "mailto:a@example.test?subject=stop#fragment", "mailto:a@example.test?body=%250a"]) {
    original.unsubscribeData = [value];
    original.internetMessageHeaders = [{ ...header, value: "<" + value + ">" }];
    await assert.rejects(plan().review(), { code: "provider_error" });
  }
  for (const patch of [{ unsubscribeEnabled: false }, { unsubscribeData: [] }, { unsubscribeData: [command, command] },
    { internetMessageHeaders: [] }, { internetMessageHeaders: [header, header] },
    { internetMessageHeaders: [{ ...header, value: header.value + ", <https://example.test>" }] }]) {
    Object.assign(original, row, patch);
    await assert.rejects(plan().review(), { code: "provider_error" });
  }
  assert.ok(calls.every(r => r.method === "GET" && r.url.startsWith(origin)));
});

test("the conflicting private preview bulk action remains unavailable", async t => {
  const { plan } = await fixture(t, "mail.folders.markRead");
  assert.throws(() => plan(), { code: "unavailable" });
});
