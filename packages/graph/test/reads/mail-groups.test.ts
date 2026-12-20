import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { defineRead } from "../../src/contracts.ts";
import { groupDirectorySpecs, groupMailSpecs } from "../../src/group-mail.ts";
import { groupDirectoryReads, groupMailReads, groupMembership } from "../../src/reads/mail-groups.ts";
import { referencePattern } from "../../src/references.ts";
import { evidenceReads, extraReads } from "../../src/registry.ts";
import { MailReader, pageExpiry, type CursorStore, type GraphGrant } from "../../src/transport.ts";

const contracts = [groupMembership, ...groupMailReads];
const group = { id: "11111111-1111-4111-8111-111111111111", displayName: "My group",
  "@odata.type": "#microsoft.graph.group", groupTypes: ["Unified"] };
const another = { ...group, id: "22222222-2222-4222-8222-222222222222" };
const recap = { topic: "Projects", lastDeliveredDateTime: "2026-01-01T00:00:00Z", hasAttachments: true };
const conversation = { ...recap, id: "CONV=" };
const thread = { ...recap, id: "THREAD=", isLocked: false };
const post = { id: "POST=", conversationThreadId: thread.id, conversationId: conversation.id,
  receivedDateTime: recap.lastDeliveredDateTime, hasAttachments: true, categories: ["Work"],
  lastModifiedDateTime: recap.lastDeliveredDateTime, body: "PRIVATE", sender: "PRIVATE" };
const attachment = { id: "ATT=", name: "Report", contentType: "text/plain", size: 23, isInline: false, contentBytes: "PRIVATE" };
const root = "/v1.0/groups/" + group.id;
const nested = root + "/conversations/CONV%3D";

function setup(t: TestContext, selected = contracts) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const store = new Map<string, string>();
  const cursors: CursorStore = {
    async get(_, key) { return store.get(key); },
    async put(_, value, _until, check) {
      check();
      assert.doesNotMatch(value, /PRIVATE|Projects|My group|Report/);
      const key = crypto.randomUUID();
      store.set(key, value);
      return key;
    },
  };
  const calls: URL[] = [];
  const authorities: string[] = [];
  const queue: unknown[] = [];
  const grant: GraphGrant = {
    identity: { tid: "tenant", oid: "member" }, clientId: "client", lineage: "current",
    revision: 1, generation: 1, rev: "rev", policyVersion: "one", rights: selected.map(c => c.right),
    recheck() {},
    async dispatch(op, prepare) {
      authorities.push(op);
      return prepare("synthetic")();
    },
  };
  const reader = new MailReader(() => cursors, {
    exec(query, ...args) { return db.prepare(query).all(...args); },
  }, selected);
  t.mock.method(globalThis, "fetch", async (req: Request) => {
    assert.equal(req.method, "GET");
    assert.equal(req.body, null);
    const url = new URL(req.url);
    calls.push(url);
    assert.equal(url.origin, "https://graph.microsoft.com");
    assert.ok(queue.length > 0);
    return Response.json(queue.shift());
  });
  const pass = { value: [group] };
  async function members() {
    queue.push({ value: [group, another, { ...group, groupTypes: [] }, { "@odata.type": "#microsoft.graph.directoryRole" }] });
    const page = await reader.read(grant, "mail.groups.memberships", {});
    assert.equal(page.items.length, 2);
    assert.doesNotMatch(JSON.stringify(page), /11111111|22222222|groupTypes|Unified|directoryRole/);
    assert.match(String(page.items[0]!.id), referencePattern);
    return { first: page.items[0]!.id, second: page.items[1]!.id, expiresAt: pageExpiry(page) };
  }
  async function read(name: string, args: Record<string, unknown>, path: string, result: object, cursor?: string) {
    const op = "mail.groups." + name;
    queue.push(pass, result, pass);
    const page = await reader.read(grant, op, args, cursor);
    assert.deepEqual(authorities.slice(-3), ["mail.groups.memberships", op, "mail.groups.memberships"]);
    for (const probe of [calls.at(-3)!, calls.at(-1)!]) {
      assert.equal(probe.pathname, "/v1.0/me/memberOf");
      assert.deepEqual(Object.fromEntries(probe.searchParams), { $select: "id,groupTypes", $top: "999" });
    }
    assert.equal(calls.at(-2)!.pathname, path);
    assert.doesNotMatch(calls.at(-2)!.search, /body|contentBytes|sender|expand|filter/);
    assert.doesNotMatch(JSON.stringify(page), /11111111|CONV=|THREAD=|POST=|ATT=|PRIVATE|conversationThreadId|conversationId/);
    assert.match(String(page.items[0]!.id), referencePattern);
    return page;
  }
  return { grant, reader, store, calls, queue, pass, read, members };
}

test("group directory proofs stay out of the approved group mail candidates", () => {
  assert.equal(contracts.length, 12);
  assert.equal(groupDirectoryReads.length, 3);
  for (const read of groupDirectoryReads) {
    assert.ok(evidenceReads.includes(read));
    assert.ok(!extraReads.some(registered => registered.right.id === read.right.id));
    assert.equal(read.operation.effect, "read");
    assert.deepEqual(read.right.scopes, ["GroupMember.Read.All"]);
    assert.doesNotMatch(JSON.stringify(read.operation.example), /11111111/);
  }
  for (const read of contracts) {
    assert.ok(evidenceReads.includes(read));
    assert.ok(extraReads.includes(read));
    assert.equal(read.operation.effect, "read");
    assert.equal(read.operation.args.additionalProperties, false);
    assert.deepEqual(read.right.scopes, [read === groupMembership ? "GroupMember.Read.All" : "Group-Conversation.Read.All"]);
    assert.doesNotMatch(JSON.stringify(read.operation.example), /11111111/);
  }
  for (const spec of [...groupMailSpecs(), ...groupDirectorySpecs()]) {
    const descriptor = { ...spec, label: groupMembership.operation.label, terms: "test", description: "test",
      source: "Outlook", topic: "mail.groups", example: {} };
    for (const drift of [{ skipSelect: true }, { path: "/groups" }, { scope: "Group.Read.All" },
      { version: "beta" }, { fields: { id: "id", body: "string" } }, { groupMail: undefined }]) {
      assert.throws(() => defineRead(Object.assign({}, descriptor, drift)));
    }
  }
});

for (const within of [false, true]) {
  test((within ? "conversation" : "group") + " threads, posts and attachment metadata retain the exact protected chain", async t => {
    const { members, calls, read, reader, grant } = setup(t);
    const { first, second, expiresAt } = await members();
    const args: Record<string, unknown> = { groupId: first };
    if (within) {
      args.conversationId = (await read("conversations", args, root + "/conversations", { value: [conversation] })).items[0]!.id;
      assert.equal(calls.at(-2)!.searchParams.has("$top"), false);
    }
    const path = (within ? nested : root) + "/threads";
    const threadPage = await read(within ? "conversationThreads" : "threads", args, path, { value: [thread] });
    args.threadId = threadPage.items[0]!.id;
    const selected = path + "/THREAD%3D";
    const one = await read(within ? "conversationThread" : "thread", args, selected, thread);
    assert.equal(one.items[0]!.id, args.threadId);
    const posts = selected + "/posts";
    const postPage = await read(within ? "conversationPosts" : "posts", args, posts, { value: [post] });
    assert.equal(calls.at(-2)!.searchParams.has("$top"), false);
    args.postId = postPage.items[0]!.id;
    const item = posts + "/POST%3D";
    const detail = await read(within ? "conversationPost" : "post", args, item, post);
    assert.equal(detail.items[0]!.id, args.postId);
    const name = within ? "conversationAttachments" : "attachments";
    const files = await read(name, args, item + "/attachments", { value: [attachment] });
    assert.equal(files.items[0]!.name, "Report");
    assert.equal(pageExpiry(files), expiresAt);
    const count = calls.length;
    const op = "mail.groups." + name;
    for (const substitute of [{ groupId: second }, { groupId: group.id }, { postId: post.id }, { threadId: args.postId }]) {
      await assert.rejects(reader.read(grant, op, { ...args, ...substitute }), { code: "invalid_arguments" });
    }
    await assert.rejects(reader.read({ ...grant, generation: 2 }, op, args), { code: "invalid_arguments" });
    for (const issuer of contracts.filter(c => c.right.id === "mail.groups.memberships" || c.right.id === op)) {
      const rights = grant.rights.filter(right => right.id !== issuer.right.id);
      await assert.rejects(reader.read({ ...grant, rights }, op, args), { code: "unavailable" });
    }
    assert.equal(calls.length, count);
  });
}

test("reject role-only and ambiguous memberships, mismatched post parents and membership changes during continuation", async t => {
  const { members, calls, read, queue, grant, reader, pass, store } = setup(t);
  const { first: groupId } = await members();
  const args = { groupId };
  const collection = root + "/threads";
  const plan = groupMailReads.find(c => c.operation.op === "mail.groups.threads")!.plan({ groupId: group.id });
  const page = await read("threads", args, collection, { value: [thread], "@odata.nextLink": plan.url.href + "&$skip=1" });
  const before = store.size;
  for (const value of [[group, group], [another], [{ ...group, groupTypes: null }], [{ ...group, "@odata.type": "#microsoft.graph.directoryRole" }]]) {
    queue.push({ value });
    await assert.rejects(reader.read(grant, "mail.groups.threads", args, page.cursor), { code: "provider_error" });
    assert.equal(calls.at(-1)!.pathname, "/v1.0/me/memberOf");
  }
  queue.push(pass, { value: [thread] }, { value: [{ ...group, groupTypes: ["Unified", "DynamicMembership"] }] });
  await assert.rejects(reader.read(grant, "mail.groups.threads", args, page.cursor), { code: "unavailable" });
  assert.equal(calls.at(-2)!.searchParams.get("$skip"), "1");
  queue.push(pass, { value: [{ ...post, conversationThreadId: "Other" }] }, pass);
  await assert.rejects(reader.read(grant, "mail.groups.posts", { ...args, threadId: page.items[0]!.id }), { code: "provider_error" });
  assert.equal(store.size, before);
});

test("the group directory summary returns the original reference only for that exact current Unified group", async t => {
  const { members, calls, read, reader, grant, pass, queue } = setup(t, [groupMembership, ...groupDirectoryReads]);
  const { first: groupId } = await members();
  const summary = { ...group, visibility: "Private", description: "PRIVATE" };
  const args = { groupId };
  const page = await read("summary", args, root, summary);
  assert.deepEqual(Object.keys(page.items[0]!).sort(), ["displayName", "id", "visibility"]);
  assert.equal(page.items[0]!.id, groupId);
  assert.equal(page.items[0]!.visibility, "Private");
  assert.equal(calls.at(-2)!.searchParams.get("$select"), "id,displayName,visibility,groupTypes");
  for (const patch of [{ id: another.id }, { groupTypes: [] }, { "@odata.type": "#microsoft.graph.user" }]) {
    queue.push(pass, { ...summary, ...patch }, pass);
    await assert.rejects(reader.read(grant, "mail.groups.summary", args), { code: "provider_error" });
  }
});

for (const role of ["members", "owners"]) {
  test("group " + role + " return only directly listed user names after current direct membership checks", async t => {
    const op = "mail.groups." + role;
    const descriptor = groupDirectoryReads.find(r => r.operation.op === op)!;
    const { members, calls, queue, grant, reader, pass } = setup(t, [groupMembership, descriptor]);
    const { first: groupId } = await members();
    const args = { groupId };
    const user = { "@odata.type": "#microsoft.graph.user", id: another.id, displayName: "User", mail: "PRIVATE" };
    const service = { ...user, "@odata.type": "#microsoft.graph.servicePrincipal", displayName: "PRIVATE" };
    const value = [user, service, group, { ...user, displayName: null }];
    queue.push(pass, { value }, pass);
    const page = await reader.read(grant, op, args);
    assert.deepEqual(page.items.map(row => Object.entries(row)), [[["displayName", "User"]], [["displayName", null]]]);
    const call = calls.at(-2)!;
    assert.equal(call.pathname, root + "/" + role);
    assert.deepEqual(Object.fromEntries(call.searchParams), { $top: "5", $select: "displayName" });
    assert.deepEqual(descriptor.right.scopes, ["GroupMember.Read.All"]);
    assert.doesNotMatch(JSON.stringify(page), /PRIVATE|22222222|11111111/);
    for (const malformed of [[{ displayName: "Missing type" }], Array(6).fill(service)]) {
      queue.push(pass, { value: malformed }, pass);
      await assert.rejects(reader.read(grant, op, args), { code: "provider_error" });
    }
    queue.push(pass, { value }, { value: [another] });
    await assert.rejects(reader.read(grant, op, args));
    const count = calls.length;
    await assert.rejects(reader.read(grant, op, { groupId: group.id }));
    await assert.rejects(reader.read({ ...grant, rights: [descriptor.right] }, op, args));
    await assert.rejects(reader.read({ ...grant, rights: [groupMembership.right] }, op, args));
    assert.equal(calls.length, count);
  });
}
