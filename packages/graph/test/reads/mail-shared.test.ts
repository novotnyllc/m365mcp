import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { memberLookup, sharedInboxReads } from "../../src/reads/mail-shared.ts";
import { reads as own } from "../../src/reads/mail.ts";
import { MailReader, type CursorStore, type GraphGrant } from "../../src/transport.ts";

const lookup = "mail.shared.lookup";
const inbox = "mail.shared.inbox";
const messages = "mail.shared.messages";
const message = "mail.shared.message";
const identity = { tid: "11111111-1111-4111-8111-111111111111", oid: "22222222-2222-4222-8222-222222222222" };
const member = {
  id: "33333333-3333-4333-8333-333333333333", displayName: "Pat", mail: "pat@example.test",
  userType: "Member", creationType: null, externalUserState: null,
};
const other = { ...member, mail: "alex@example.test", id: "44444444-4444-4444-8444-444444444444" };
const folder = { id: "F=", displayName: "Inbox", totalItemCount: 20, unreadItemCount: 4 };
const summary = { id: "M=", subject: "Report", categories: ["Team"], flag: { flagStatus: "flagged" } };
const row = {
  ...summary, parentFolderId: folder.id, isDraft: false, isRead: true, hasAttachments: true,
  body: { content: "PRIVATE" }, recipients: ["PRIVATE"], attachments: ["PRIVATE"],
};
const path = "/v1.0/users/" + member.id + "/mailfolders('Inbox')";
const shared = [memberLookup, ...sharedInboxReads];

function fixture(t: TestContext) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const store = new Map<string, string>();
  const cursors: CursorStore = {
    async put(_, record, _expires, check) {
      check();
      assert.doesNotMatch(record, /PRIVATE|pat@example|Report|"Inbox"/);
      const key = crypto.randomUUID();
      store.set(key, record);
      return key;
    },
    async get(_, key) { return store.get(key); },
  };
  const reader = new MailReader(() => cursors, {
    exec(query, ...params) { return db.prepare(query).all(...params); },
  }, [...own, ...shared]);
  const authorities: string[] = [];
  const grant: GraphGrant = {
    identity, clientId: "client", lineage: "one", generation: 1, revision: 1, rev: "current",
    rights: shared.map(entry => entry.right), policyVersion: "p", recheck() {},
    async dispatch(id, prepare) {
      authorities.push(id);
      return prepare("synthetic")();
    },
  };
  const calls: Request[] = [];
  const replies: object[] = [];
  t.mock.method(globalThis, "fetch", async (req: Request) => {
    calls.push(req);
    const reply = replies.shift();
    assert.ok(reply, "unexpected request");
    return reply instanceof Response ? reply : Response.json(reply);
  });
  async function select(peer = member) {
    replies.push({ value: [peer] });
    const result = await reader.read(grant, lookup, { email: peer.mail });
    const userId = result.items[0]?.id;
    assert.match(String(userId), /^ref_/);
    assert.deepEqual(result, { complete: true, items: [{ id: userId, displayName: peer.displayName, mail: peer.mail }] });
    return { userId };
  }
  async function locate(peer = member) {
    const args = await select(peer);
    replies.push(peer, folder, peer);
    const result = await reader.read(grant, inbox, args);
    const folderId = result.items[0]?.id;
    assert.match(String(folderId), /^ref_/);
    assert.deepEqual(result, { complete: true, items: [{ ...folder, id: folderId }] });
    return { ...args, folderId };
  }
  async function list() {
    const args = await locate();
    replies.push(member, { value: [row] }, member);
    const result = await reader.read(grant, messages, { ...args, limit: 2 });
    const messageId = result.items[0]?.id;
    assert.match(String(messageId), /^ref_/);
    assert.deepEqual(result, { complete: true, items: [{ ...summary, id: messageId }] });
    return { ...args, messageId };
  }
  return { reader, store, grant, calls, replies, authorities, select, locate, list };
}

test("delegated Inbox access uses only the selected member and three documented routes", async t => {
  const { reader, grant, calls, replies, authorities, list } = fixture(t);
  assert.deepEqual(shared.map(entry => entry.right.id), [lookup, inbox, messages, message]);
  for (const { operation, right, transport } of shared) {
    assert.equal(transport.method, "GET");
    assert.equal(operation.topic, "mail.shared");
    assert.equal(right.effect, "read");
    assert.deepEqual(right.scopes, [right.id === lookup ? "User.Read.All" : "Mail.Read.Shared"]);
    assert.deepEqual(Object.keys(operation.label), ["en", "es", "ja"]);
  }
  const input = await list();
  replies.push(member, row, member);
  const result = await reader.read(grant, message, input);
  const id = result.items[0]?.id;
  assert.match(String(id), /^ref_/);
  assert.deepEqual(result, { complete: true, items: [{ ...summary, id, isRead: true, isDraft: false, hasAttachments: true }] });
  assert.deepEqual(authorities, [lookup, lookup, inbox, lookup, lookup, messages, lookup, lookup, message, lookup]);
  assert.equal(calls.length, 10);
  for (const [i, req] of calls.entries()) {
    const url = new URL(req.url);
    assert.equal(url.origin, "https://graph.microsoft.com");
    assert.equal(req.method, "GET");
    assert.equal(req.body, null);
    assert.equal(req.redirect, "manual");
    const query = Object.fromEntries(url.searchParams);
    if (i === 0) {
      assert.equal(url.pathname, "/v1.0/users");
      assert.deepEqual(query, { $select: "id,displayName,mail,userType,externalUserState,creationType",
        $top: "2", $filter: "mail eq 'pat@example.test'" });
    } else if (i === 2) {
      assert.equal(url.pathname, path);
      assert.deepEqual(query, { $select: "id,displayName,totalItemCount,unreadItemCount" });
    } else if (i === 5) {
      assert.equal(url.pathname, path + "/messages");
      assert.deepEqual(query, { $select: "id,subject,categories,flag,parentFolderId", $top: "2" });
    } else if (i === 8) {
      assert.equal(url.pathname, path + "/messages/M%3D");
      assert.deepEqual(query, { $select: "id,subject,categories,flag,isRead,isDraft,hasAttachments,parentFolderId" });
    } else {
      assert.equal(url.pathname, "/v1.0/users/" + member.id);
      assert.deepEqual(query, { $select: "id,mail,userType,externalUserState,creationType" });
    }
  }
});

test("a delegated Inbox requires one exact verified non-self member and cannot enumerate the directory", async t => {
  const { reader, grant, calls, replies, store } = fixture(t);
  const email = member.mail;
  for (const input of [{}, { email: "*" }, { email, limit: 1 }, { email, userId: member.id },
    { email, tenant: identity.tid }, { email, account: "other" }, { email: "a@example.test' or true" }]) {
    await assert.rejects(reader.read(grant, lookup, input), { code: "invalid_arguments" });
  }
  const rights = [{ ...memberLookup.right, scopes: ["User.ReadBasic.All"] }];
  await assert.rejects(reader.read({ ...grant, rights }, lookup, { email }), { code: "unavailable" });
  assert.equal(calls.length, 0);
  for (const changed of [{ id: identity.oid }, { mail: other.mail }, { userType: "Guest" }, { userType: undefined },
    { externalUserState: "Accepted" }, { creationType: "Invitation" }, { externalUserState: undefined }]) {
    replies.push({ value: [{ ...member, ...changed }] });
    await assert.rejects(reader.read(grant, lookup, { email }));
  }
  replies.push({ value: [member, member] }, { value: [member], "@odata.nextLink": "https://graph.microsoft.com/v1.0/users" });
  await assert.rejects(reader.read(grant, lookup, { email }));
  await assert.rejects(reader.read(grant, lookup, { email }));
  assert.equal(replies.length, 0);
  assert.equal(store.size, 0);
});

test("delegated access cannot borrow personal or calendar rights, switch members, or skip an issuer", async t => {
  const { reader, grant, calls, list, locate } = fixture(t);
  const selected = await list();
  const alternate = await locate(other);
  calls.length = 0;
  for (const [op, args] of [
    [inbox, { userId: selected.userId }],
    [messages, { userId: selected.userId, folderId: selected.folderId }],
    [message, selected],
  ] as const) {
    for (const [key, raw] of Object.entries({ userId: member.id, folderId: folder.id, messageId: row.id })) {
      if (key in args) await assert.rejects(reader.read(grant, op, { ...args, [key]: raw }), { code: "invalid_arguments" });
    }
    for (const scope of ["Mail.Read", "Mail.ReadWrite", "Calendars.Read.Shared"]) {
      const rights = grant.rights.map(right => right.id === op ? { ...right, scopes: [scope] } : right);
      await assert.rejects(reader.read({ ...grant, rights }, op, args), { code: "unavailable" });
    }
    const rights = grant.rights.filter(right => right.id !== lookup);
    await assert.rejects(reader.read({ ...grant, rights }, op, args), { code: "unavailable" });
    await assert.rejects(reader.read({ ...grant, lineage: "another" }, op, args), { code: "invalid_arguments" });
    await assert.rejects(reader.read(grant, op, { ...args, email: other.mail }), { code: "invalid_arguments" });
  }
  for (const wrong of [{ userId: alternate.userId }, { folderId: alternate.folderId }, alternate]) {
    await assert.rejects(reader.read(grant, message, { ...selected, ...wrong }), { code: "invalid_arguments" });
  }
  for (const issuer of [inbox, messages]) {
    const rights = grant.rights.filter(right => right.id !== issuer);
    await assert.rejects(reader.read({ ...grant, rights }, message, selected), { code: "unavailable" });
  }
  const withPersonal = { ...grant, rights: [...grant.rights, ...own.map(entry => entry.right)] };
  await assert.rejects(reader.read(withPersonal, "mail.attachments.list", { messageId: selected.messageId }),
    { code: "invalid_arguments" });
  await assert.rejects(reader.read(withPersonal, "mail.folders.message",
    { folderId: selected.folderId, messageId: selected.messageId }), { code: "invalid_arguments" });
  assert.equal(calls.length, 0);
});

test("stale member or folder proof blocks delegated results and no access failure falls back to personal mail", async t => {
  const { reader, grant, calls, list, replies, store } = fixture(t);
  const args = await list();
  const saved = store.size;
  calls.length = 0;
  replies.push({ ...member, mail: other.mail });
  await assert.rejects(reader.read(grant, message, args), { code: "provider_error" });
  assert.equal(calls.length, 1);
  for (const changed of [{ userType: "Guest" }, { id: other.id }, { mail: other.mail }]) {
    replies.push(member, row, { ...member, ...changed });
    await assert.rejects(reader.read(grant, message, args), { code: "provider_error" });
  }
  replies.push(member, { ...row, parentFolderId: "elsewhere" }, member);
  await assert.rejects(reader.read(grant, message, args), { code: "provider_error" });
  assert.equal(replies.length, 0);
  const before = calls.length;
  replies.push(member, Response.json({ error: { code: "AccessDenied" } }, { status: 403 }));
  await assert.rejects(reader.read(grant, message, args));
  assert.equal(calls.length, before + 2);
  assert.equal(store.size, saved);
  assert.ok(calls.every(req => new URL(req.url).pathname.startsWith("/v1.0/users/" + member.id + "/") ||
    new URL(req.url).pathname === "/v1.0/users/" + member.id));
});

test("each continuation rechecks the delegated member and binds the selected Inbox", async t => {
  const { reader, grant, calls, locate, replies, store } = fixture(t);
  const input = { ...await locate(), limit: 1 };
  const url = new URL("https://graph.microsoft.com" + path + "/messages");
  url.searchParams.set("$select", "id,subject,categories,flag,parentFolderId");
  url.searchParams.set("$top", "1");
  url.searchParams.set("$skip", "1");
  replies.push(member, { value: [row], "@odata.nextLink": url.href }, member);
  const result = await reader.read(grant, messages, input);
  assert.ok(result.cursor);
  const previous = calls.length;
  const saved = store.size;
  replies.push({ ...member, externalUserState: "PendingAcceptance" });
  await assert.rejects(reader.read(grant, messages, input, result.cursor), { code: "provider_error" });
  assert.equal(calls.length, previous + 1);
  replies.push(member, { value: [{ ...row, parentFolderId: "other" }] }, member);
  await assert.rejects(reader.read(grant, messages, input, result.cursor), { code: "provider_error" });
  assert.equal(store.size, saved);
  replies.push(member, { value: [{ ...row, id: "next" }] }, member);
  const next = await reader.read(grant, messages, input, result.cursor);
  assert.equal(next.complete, true);
  assert.equal(next.items.length, 1);
  assert.match(String(next.items[0]?.id), /^ref_/);
  assert.equal(calls.at(-2)?.url, url.href);
});
