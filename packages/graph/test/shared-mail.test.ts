import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test from "node:test";
import { defineRead } from "../src/contracts.ts";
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

test("member freshness probes require the original issuer and exact SMTP binding on both sides of a delegated read", async t => {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const records = new Map<string, string>();
  const reads = [defineRead(lookup), defineRead(inbox)];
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
