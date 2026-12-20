import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { evidenceReads, extraReads } from "../src/registry.ts";
import { calendarMemberLookup, sharedCalendarReads } from "../src/reads/calendar-shared.ts";
import { memberLookup as peopleMemberLookup, sharedPeopleReads } from "../src/reads/people-shared.ts";
import { groupMembership, groupMailReads } from "../src/reads/mail-groups.ts";
import { groupMailSpecs } from "../src/group-mail.ts";
import { peopleRoute } from "../src/shared-people.ts";
import { defineRead, type ReadContract } from "../src/contracts.ts";
import { MailReader, type GraphGrant } from "../src/transport.ts";

const email = "peer@example.invalid";
const oid = "12345678-1234-4321-8123-123456789abc";
const tid = "12345678-1234-4321-8123-123456789def";
const peer = { id: "22345678-1234-4321-8123-123456789abc", mail: email, displayName: "Pat", userType: "Member",
  creationType: null, externalUserState: null };
const common = {
  method: "GET", version: "v1.0", effect: "read", topic: "mail.shared", source: "Directory", revision: "1",
  terms: "delegated", label: { en: "Show", es: "Mostrar", ja: "表示" }, description: "Show details.", target: "users",
} as const;
const lookup = {
  ...common, op: "mail.shared.lookup", scope: "User.Read.All", path: "/users", sharedMailboxMember: true,
  operationId: "users.user.ListUser", documentation: "user-list", args: { email: "smtp" }, example: { email },
  filter: { field: "mail", op: "eq", arg: "email" }, paging: "page",
  fields: { id: "guid", displayName: "string", mail: "string" }, produces: { field: "id", kind: "mail.sharedPeer" },
} as const;
const inbox = {
  ...common, op: "mail.shared.inbox", scope: "Mail.Read.Shared", sharedMailbox: true,
  path: "/users/{user-id}/mailfolders('Inbox')", operationId: "v1.0:concepts/outlook-share-messages-folders.md#GET /users/{}/mailfolders('Inbox')",
  documentation: "outlook-share-messages-folders", args: { userId: "guid" }, ids: { "user-id": "userId" },
  example: { userId: peer.id }, consumes: { userId: { kind: "mail.sharedPeer", from: [lookup.op] } },
  paging: "single", fields: { id: "id", displayName: "string", totalItemCount: "number", unreadItemCount: "number" },
  produces: { field: "id", kind: "mail.sharedInbox" },
} as const;

test("the delegated Inbox requires an exact, independent member lookup and fixed folder", () => {
  const member = defineRead(lookup);
  const step = member.plan({ email }, { oid, tid });
  assert.equal(step.url.searchParams.get("$top"), "2");
  assert.equal(step.url.searchParams.get("$filter"), "mail eq '" + email + "'");
  assert.throws(() => member.plan({ email, limit: 1 }, { oid, tid }), { code: "invalid_arguments" });
  assert.throws(() => step.constrain([peer, peer]), { code: "provider_error" });
  for (const change of [{ id: oid }, { id: oid.toUpperCase() }, { userType: "Guest" }, { externalUserState: "Accepted" },
    { creationType: "Invitation" }, { creationType: undefined }, { mail: email.toUpperCase() }]) {
    assert.throws(() => step.project({ ...peer, ...change }));
  }
  assert.deepEqual(step.project(peer), { id: peer.id, displayName: peer.displayName, mail: email });
  for (const change of [{ scope: "User.ReadBasic.All" }, { filter: undefined }, { sharedMailboxMember: undefined },
    { fields: { ...lookup.fields, userType: "string" } as const }]) assert.throws(() => defineRead({ ...lookup, ...change }));
  for (const change of [{ scope: "Mail.Read" }, { path: "/users/{user-id}/mailfolders('Drafts')" },
    { sharedMailbox: undefined }, { fields: { ...inbox.fields, body: "string" } as const },
    { consumes: { userId: { kind: "mail.sharedPeer", from: ["people.directory.lookup"] } } }]) {
    assert.throws(() => defineRead({ ...inbox, ...change }));
  }
});

function fixture(t: TestContext, reads: ReadContract[]) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const records = new Map<string, string>();
  const reader = new MailReader(() => ({
    async put(_, data) {
      const key = String(records.size + 1).padStart(30, "a");
      records.set(key, data);
      return key;
    },
    async get(_, key) { return records.get(key); },
  }), { exec(q, ...args) { return db.prepare(q).all(...args); } }, reads);
  const authorities: string[] = [];
  const grant: GraphGrant = {
    identity: { tid, oid }, clientId: "client", lineage: "test", generation: 1,
    revision: 1, rev: "current", policyVersion: "v1", rights: reads.map(r => r.right),
    recheck() {}, async dispatch(id, prepare) { authorities.push(id); return prepare("synthetic")(); },
  };
  return { reader, records, grant, authorities };
}

test("member freshness probes require the original issuer and exact SMTP binding on both sides of a delegated read", async t => {
  const reads = [defineRead(lookup), defineRead(inbox)];
  const { reader, records, grant, authorities } = fixture(t, reads);
  const folder = { id: "folder", displayName: "Inbox", totalItemCount: 1, unreadItemCount: 0 };
  const responses: unknown[] = [{ value: [peer], "@odata.nextLink": "unexpected" }, { value: [peer] }];
  t.mock.method(globalThis, "fetch", async () => Response.json(responses.shift()));
  await assert.rejects(reader.read(grant, lookup.op, { email }), { code: "provider_error" });
  const userId = (await reader.read(grant, lookup.op, { email })).items[0]?.id;
  assert.match(String(userId), /^ref_/);
  assert.equal([...records.values()].join("").includes(email), false);
  const hidden = { ...grant, rights: [{ ...reads[1]!.right, scopes: [lookup.scope, inbox.scope] }] };
  await assert.rejects(reader.read(hidden, inbox.op, { userId }), { code: "unavailable" });
  await assert.rejects(reader.read(grant, inbox.op, { userId: peer.id }), { code: "invalid_arguments" });
  const changed = { ...peer, mail: "new@example.invalid" };
  responses.push(changed, peer, folder, changed);
  for (let i = 0; i < 2; i++) await assert.rejects(reader.read(grant, inbox.op, { userId }), { code: "provider_error" });
  assert.equal(records.size, 1);
  assert.deepEqual(authorities, [lookup.op, lookup.op, lookup.op, lookup.op, inbox.op, lookup.op]);
  responses.push(peer, folder, peer);
  const page = await reader.read(grant, inbox.op, { userId });
  assert.match(String(page.items[0]?.id), /^ref_/);
  assert.deepEqual(authorities.slice(-3), [lookup.op, inbox.op, lookup.op]);
});

const member = {
  ...common, op: "people.directory.member", topic: "people.colleague", scope: lookup.scope, path: "/users",
  operationId: lookup.operationId, documentation: lookup.documentation, paging: "page", sharedMember: "people",
  args: lookup.args, filter: lookup.filter, fields: lookup.fields, example: { email }, produces: { field: "id", kind: "people.member" },
} as const;
const knownFolder = "Folder=";
const folderSpec = {
  ...common, ...peopleRoute("people.shared.folder"), topic: "people.shared", sharedResource: "people",
  example: { userId: peer.id, knownFolder },
} as const;
const contacts = {
  ...common, ...peopleRoute("people.shared.contacts"), topic: "people.shared", sharedResource: "people",
  example: { userId: peer.id, folderId: knownFolder },
} as const;

test("member and folder selectors are confined to their own exact lookup route", () => {
  for (const change of [{ sharedMember: undefined }, { sharedMember: "calendar" as const }, { path: "/users/all" },
    { scope: "User.ReadBasic.All" }, { op: "calendar.shared.lookup" }, { produces: lookup.produces }]) {
    assert.throws(() => defineRead({ ...member, ...change }));
  }
  for (const change of [{ sharedResource: undefined }, { op: "people.shared.contacts" },
    { path: "/users/{user-id}/contacts/{contactFolder-id}" }, { consumes: inbox.consumes }]) {
    assert.throws(() => defineRead({ ...folderSpec, ...change }));
  }
  const plan = defineRead(member).plan({ email }, { tid, oid });
  assert.equal(plan.url.searchParams.get("$select"), "id,displayName,mail,userType,externalUserState,creationType,accountEnabled");
  for (const blocked of [peer, { ...peer, accountEnabled: false }, { ...peer, accountEnabled: true, userType: "Guest" }]) {
    assert.throws(() => plan.project(blocked), { code: "provider_error" });
  }
});

test("a known contact folder seals only after member and access checks, and both are repeated around contact reads", async t => {
  const { reader, grant, authorities, records } = fixture(t, [member, folderSpec, contacts, lookup].map(defineRead));
  const enabled = { ...peer, accountEnabled: true };
  const folder = { id: knownFolder };
  const page = { value: [{ id: "other", displayName: "Pat", companyName: null, parentFolderId: knownFolder }] };
  const responses: unknown[] = [{ value: [enabled] }, { value: [enabled] }];
  t.mock.method(globalThis, "fetch", async () => {
    const row = responses.shift();
    return row instanceof Response ? row : Response.json(row);
  });
  const userId = (await reader.read(grant, member.op, { email })).items[0]?.id;
  const mailbox = (await reader.read(grant, lookup.op, { email })).items[0]?.id;
  for (const id of [peer.id, mailbox]) {
    await assert.rejects(reader.read(grant, folderSpec.op, { userId: id, knownFolder }), { code: "invalid_arguments" });
  }
  assert.equal(authorities.length, 2);
  for (const status of [403, 404]) {
    responses.push(enabled, new Response("private", { status }));
    await assert.rejects(reader.read(grant, folderSpec.op, { userId, knownFolder }), { code: "provider_error" });
  }
  responses.push(enabled, folder, { ...enabled, accountEnabled: false });
  await assert.rejects(reader.read(grant, folderSpec.op, { userId, knownFolder }), { code: "provider_error" });
  assert.equal(records.size, 2);
  responses.push(enabled, folder, enabled);
  const folderId = (await reader.read(grant, folderSpec.op, { userId, knownFolder })).items[0]?.id;
  assert.match(String(folderId), /^ref_/);
  responses.push(enabled, folder, page, { id: "another" });
  await assert.rejects(reader.read(grant, contacts.op, { userId, folderId }), { code: "unavailable" });
  assert.equal(records.size, 3);
  responses.push(enabled, folder, page, folder, enabled);
  const result = await reader.read(grant, contacts.op, { userId, folderId });
  assert.match(String(result.items[0]?.id), /^ref_/);
  assert.deepEqual(authorities.slice(-5), [member.op, folderSpec.op, contacts.op, folderSpec.op, member.op]);
  assert.doesNotMatch(JSON.stringify(result), /Folder=|other|peer@example/);
});

test("delegated calendar, colleague and group contracts have a single reviewed candidate for each authority", () => {
  for (const entry of [calendarMemberLookup, ...sharedCalendarReads, peopleMemberLookup, ...sharedPeopleReads,
    groupMembership, ...groupMailReads]) {
    assert.ok(evidenceReads.includes(entry));
    assert.deepEqual(extraReads.filter(read => read.operation.op === entry.operation.op), [entry]);
  }
});

test("the grant binds hidden delegated visibility fields without projecting them", () => {
  for (const read of [...sharedCalendarReads, ...sharedPeopleReads.filter(r => r.transport.version === "beta")]) {
    const { sharedSelect } = JSON.parse(read.transport.preconditions);
    assert.ok(Array.isArray(sharedSelect) && sharedSelect.length);
    const projected = JSON.parse(read.transport.projection);
    assert.ok(sharedSelect.every(key => !Object.hasOwn(projected, key)));
  }
});

test("group conversations require positive direct membership before and after each read", async t => {
  const [source, list] = groupMailSpecs();
  const metadata = { label: common.label, source: "Groups", topic: "mail.groups", terms: "mail", description: "Fixture" };
  const issuer = defineRead({ ...metadata, ...source, example: {} });
  const selection = { ...metadata, ...list, example: { groupId: peer.id } };
  const consumer = defineRead(selection);
  assert.throws(() => defineRead({ ...selection, groupMail: undefined }));
  assert.throws(() => defineRead({ ...selection, scope: "Mail.Read" }));
  const { reader, grant, authorities, records } = fixture(t, [issuer, consumer]);
  const group = { id: peer.id, displayName: "Group", "@odata.type": "#microsoft.graph.group", groupTypes: ["Unified"] };
  const pass = { value: [group] };
  const fail = { value: [{ ...group, groupTypes: [] }] };
  const responses = [{ value: [group, ...fail.value, { "@odata.type": "#microsoft.graph.directoryRole" }] }];
  const requests: URL[] = [];
  const page = { value: [{ id: "thread", topic: "Topic", lastDeliveredDateTime: "2026-01-01", hasAttachments: false }] };
  const queue: unknown[] = [...responses, fail, pass, page, fail, pass, page, pass];
  t.mock.method(globalThis, "fetch", async (req: Request) => {
    requests.push(new URL(req.url));
    return Response.json(queue.shift());
  });
  const groups = await reader.read(grant, source.op, {});
  assert.equal(groups.items.length, 1);
  const groupId = groups.items[0]?.id;
  assert.match(String(groupId), /^ref_/);
  assert.equal(requests[0]?.searchParams.get("$select"), "id,displayName,groupTypes");
  await assert.rejects(reader.read(grant, list.op, { groupId: peer.id }), { code: "invalid_arguments" });
  for (const length of [2, 5]) {
    await assert.rejects(reader.read(grant, list.op, { groupId }), { code: "provider_error" });
    assert.equal(requests.length, length);
    assert.equal(records.size, 1);
  }
  const result = await reader.read(grant, list.op, { groupId });
  assert.match(String(result.items[0]?.id), /^ref_/);
  assert.deepEqual(authorities.slice(-3), [source.op, list.op, source.op]);
  assert.equal(requests.at(-1)?.pathname, "/v1.0/me/memberOf");
  assert.equal(requests.at(-1)?.searchParams.get("$top"), "999");
});
