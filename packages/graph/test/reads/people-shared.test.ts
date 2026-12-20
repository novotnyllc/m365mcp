import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { memberLookup, sharedPeopleReads } from "../../src/reads/people-shared.ts";
import { memberLookup as inboxLookup } from "../../src/reads/mail-shared.ts";
import { MailReader, type GraphGrant, type Page } from "../../src/transport.ts";

const lookup = "people.directory.member";
const locate = "people.shared.folder";
const list = "people.shared.contacts";
const detail = "people.shared.contact";
const reads = [memberLookup, ...sharedPeopleReads, inboxLookup];
const identity = { tid: "11111111-1111-4111-8111-111111111111", oid: "22222222-2222-4222-8222-222222222222" };
const member = {
  id: "33333333-3333-4333-8333-333333333333", displayName: "Sample", mail: "sample@example.test",
  userType: "Member", creationType: null, externalUserState: null, accountEnabled: true,
};
const other = { ...member, id: "44444444-4444-4444-8444-444444444444", mail: "other@example.test" };
const folder = { id: "KnownFolder=", displayName: "PRIVATE" };
const contact = {
  id: "Contact=", parentFolderId: folder.id, displayName: "Example", companyName: null, jobTitle: "Engineer",
  emailAddresses: [{ name: "PRIVATE", address: "c@example.test" }], businessPhones: ["555-0101"], personalNotes: "PRIVATE",
};

function ref(page: Page) {
  const value = page.items[0]?.id;
  assert(typeof value === "string" && value.startsWith("ref_"));
  return value;
}

function setup(t: TestContext) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const stored = new Map<string, string>();
  const reader = new MailReader(() => ({
    async get(_, key) { return stored.get(key); },
    async put(_, value, _expires, recheck) {
      recheck();
      assert.doesNotMatch(value, /PRIVATE|@example.test|Engineer/);
      const key = crypto.randomUUID();
      stored.set(key, value);
      return key;
    },
  }), { exec(query, ...params) { return db.prepare(query).all(...params); } }, reads);
  const rights: string[] = [];
  const grant: GraphGrant = {
    identity, clientId: "test", lineage: "one", generation: 1, revision: 1, rev: "now", policyVersion: "p",
    rights: reads.map(entry => entry.right), recheck() {},
    dispatch(id, prepare) { rights.push(id); return prepare("synthetic")(); },
  };
  const requests: URL[] = [];
  const replies: object[] = [];
  t.mock.method(globalThis, "fetch", async (req: Request) => {
    assert.equal(req.method, "GET");
    const url = new URL(req.url);
    assert.equal(url.origin, "https://graph.microsoft.com");
    requests.push(url);
    const reply = replies.shift();
    assert(reply, "unexpected request");
    return reply instanceof Response ? reply : Response.json(reply);
  });
  async function select(row = member, op = lookup) {
    replies.push({ value: [row] });
    const page = await reader.read(grant, op, { email: row.mail });
    const userId = ref(page);
    assert.deepEqual(page.items, [{ id: userId, displayName: row.displayName, mail: row.mail }]);
    return { userId };
  }
  async function verify() {
    const peer = await select();
    replies.push(member, folder, member);
    const page = await reader.read(grant, locate, { ...peer, knownFolder: folder.id });
    const folderId = ref(page);
    assert.deepEqual(page.items, [{ id: folderId }]);
    return { ...peer, folderId };
  }
  return { reader, grant, requests, replies, rights, select, verify, stored };
}

test("shared contacts recheck membership and folder rights on both sides of every contact read", async t => {
  const { reader, grant, requests, replies, rights, verify } = setup(t);
  const target = await verify();
  replies.push(member, folder, { value: [contact] }, folder, member);
  const page = await reader.read(grant, list, target);
  const contactId = ref(page);
  const summary = { id: contactId, displayName: contact.displayName, companyName: null };
  assert.deepEqual(page.items, [summary]);
  replies.push(member, folder, contact, folder, member);
  const item = await reader.read(grant, detail, { ...target, contactId });
  assert.deepEqual(item.items, [{ ...summary, jobTitle: contact.jobTitle,
    emailAddresses: [{ address: "c@example.test" }], businessPhones: contact.businessPhones }]);
  assert.deepEqual(rights, [lookup, lookup, locate, lookup, lookup, locate, list, locate, lookup, lookup, locate, detail, locate, lookup]);
  const user = "/v1.0/users/" + member.id;
  const path = user + "/contactFolders/KnownFolder%3D";
  assert.deepEqual(requests.map(r => r.pathname), ["/v1.0/users", user, path, user,
    user, path, path + "/contacts", path, user, user, path, path + "/contacts/Contact%3D", path, user]);
  assert.equal(requests[0]?.searchParams.get("$filter"), "mail eq 'sample@example.test'");
  assert.equal(requests[1]?.searchParams.get("$select"), "id,mail,userType,externalUserState,creationType,accountEnabled");
  assert.equal(requests[2]?.searchParams.get("$select"), "id");
  assert.equal(requests[6]?.searchParams.get("$select"), "id,displayName,companyName,parentFolderId");
  assert.equal(replies.length, 0);
});

test("shared contact inputs are bound to the People member, folder and independent live grants", async t => {
  const { reader, grant, requests, select, verify } = setup(t);
  const target = await verify();
  const alternate = await select(other);
  const inbox = await select(member, inboxLookup.right.id);
  const before = requests.length;
  for (const invalid of [{ ...target, ...alternate }, { ...target, ...inbox }, { ...target, folderId: folder.id },
    { ...target, userId: member.id }, { ...target, knownFolder: folder.id }]) {
    await assert.rejects(reader.read(grant, list, invalid));
  }
  for (const id of [lookup, locate, list]) {
    await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(r => r.id !== id) }, list, target));
  }
  await assert.rejects(reader.read(grant, locate, { userId: target.userId, knownFolder: "../contacts" }));
  assert.equal(requests.length, before);
});

test("ambiguity, stale access, moved contacts and contradictory folder metadata release no new reference", async t => {
  const { reader, grant, replies, verify, stored } = setup(t);
  const target = await verify();
  const size = stored.size;
  const disabled = { ...member, accountEnabled: false };
  for (const value of [[member, member], [disabled], [{ ...member, userType: "Guest" }], [other]]) {
    replies.push({ value });
    await assert.rejects(reader.read(grant, lookup, { email: member.mail }));
  }
  for (const invalid of [[disabled], [member, { id: "Changed" }],
    [{ ...member, "@removed": {} }], [{ ...member, "@odata.type": "#microsoft.graph.orgContact" }],
    [member, { ...folder, "@odata.type": "#microsoft.graph.contact" }],
    [member, folder, { value: [contact] }, { ...folder, "@removed": {} }],
    [member, folder, { value: [{ ...contact, "@removed": {} }] }, folder, member],
    [member, folder, { value: [{ ...contact, "@odata.type": "#microsoft.graph.contactFolder" }] }, folder, member],
    [member, folder, { value: [contact] }, { id: "Moved" }],
    [member, folder, { value: [contact] }, folder, disabled],
    [member, folder, { value: [{ ...contact, parentFolderId: "Changed" }] }, folder, member]]) {
    replies.push(...invalid);
    await assert.rejects(reader.read(grant, list, target));
    assert.equal(replies.length, 0);
  }
  for (const status of [403, 404]) {
    replies.push(member, new Response(null, { status }));
    await assert.rejects(reader.read(grant, locate, { userId: target.userId, knownFolder: folder.id }), { code: "provider_error" });
  }
  assert.equal(stored.size, size);
});

test("colleague reads select one current member and omit hidden and unrequested fields", async t => {
  const { reader, grant, replies, requests, select } = setup(t);
  const args = await select();
  const name = { displayName: "Sample" };
  const issued = { ...name, issuedDate: null, issuingAuthority: null };
  for (const [op, path, row, single] of [
    ["manager", "manager", { ...name, mail: null }, true],
    ["directReports", "directReports", { ...name, mail: null }, false],
    ["photo", "photo", { width: 40, height: 40 }, true],
    ["skills", "profile/skills", { ...name, proficiency: null }, false],
    ["languages", "profile/languages", { ...name, tag: "ja" }, false],
    ["positions", "profile/positions", { isCurrent: true, detail: null }, false],
    ["projects", "profile/projects", name, false],
    ["certifications", "profile/certifications", issued, false],
    ["education", "profile/educationalActivities", { institution: name, program: null }, false],
    ["publications", "profile/publications", { ...name, publishedDate: null, publisher: null }, false],
    ["awards", "profile/awards", issued, false],
    ["patents", "profile/patents", { ...name, isPending: false, issuedDate: null }, false],
  ] as const) {
    const data = { ...row, allowedAudiences: "organization", description: "PRIVATE", id: "PRIVATE", accountEnabled: true, notes: "PRIVATE" };
    if (op === "manager" || op === "directReports") Object.assign(data, { id: other.id, "@odata.type": "#microsoft.graph.user" });
    replies.push(member, single ? data : { value: [data] }, member);
    const result = await reader.read(grant, "people.colleague." + op, args);
    assert.deepEqual(result.items, [row]);
    const version = path.startsWith("profile/") ? "beta" : "v1.0";
    assert.equal(requests.at(-2)?.pathname, "/" + version + "/users/" + member.id + "/" + path);
    assert.equal(requests.at(-2)?.searchParams.get("$select"), Object.keys(row).join(",") + (version === "beta" ? ",allowedAudiences" : ""));
  }
  replies.push(member, { ...name, mail: null }, other);
  await assert.rejects(reader.read(grant, "people.colleague.manager", args));
});

test("a colleague profile requires explicit organizational visibility on every returned item", async t => {
  const { reader, grant, replies, select } = setup(t);
  const peer = await select();
  const item = { displayName: "Example", allowedAudiences: "everyone" };
  const op = "people.colleague.projects";
  replies.push(member, { value: [item] }, member);
  assert.deepEqual((await reader.read(grant, op, peer)).items, [{ displayName: "Example" }]);
  for (const allowedAudiences of [undefined, null, "me", "family", "contacts", "groupMembers", "unknownFutureValue"]) {
    replies.push(member, { value: [item, { displayName: "PRIVATE", allowedAudiences }] }, member);
    await assert.rejects(reader.read(grant, op, peer), { code: "unavailable" });
  }
});

test("contact pagination rechecks the same member, current folder access and exact delegated scope", async t => {
  const { reader, grant, requests, replies, stored, verify } = setup(t);
  const target = { ...await verify(), limit: 1 };
  const next = new URL("https://graph.microsoft.com/v1.0/users/" + member.id + "/contactFolders/KnownFolder%3D/contacts");
  next.searchParams.set("$select", "id,displayName,companyName,parentFolderId");
  next.searchParams.set("$top", "1");
  next.searchParams.set("$skip", "1");
  replies.push(member, folder, { value: [contact], "@odata.nextLink": next.href }, folder, member);
  const { cursor } = await reader.read(grant, list, target);
  assert(cursor);
  const count = requests.length;
  const size = stored.size;
  for (const scope of ["Contacts.Read", "Contacts.ReadWrite", "Mail.Read.Shared"]) {
    const rights = grant.rights.map(right => right.id === list ? { ...right, scopes: [scope] } : right);
    await assert.rejects(reader.read({ ...grant, rights }, list, target, cursor), { code: "unavailable" });
  }
  assert.equal(requests.length, count);
  replies.push(member, new Response(null, { status: 403 }));
  await assert.rejects(reader.read(grant, list, target, cursor), { code: "provider_error" });
  assert.equal(requests.length, count + 2);
  assert.equal(stored.size, size);
  replies.push(member, folder, { value: [{ ...contact, id: "NextContact" }] }, folder, member);
  const result = await reader.read(grant, list, target, cursor);
  assert(result.complete);
  ref(result);
  assert.equal(requests.at(-3)?.href, next.href);
});

test("reporting relationships cannot return the selected peer as their own manager or report", async t => {
  const { reader, grant, replies, select, stored } = setup(t);
  const target = await select();
  const size = stored.size;
  for (const id of [member.id, "invalid"]) {
    const row = { ...member, id, "@odata.type": "#microsoft.graph.user" };
    replies.push(member, row, member, member, { value: [row] }, member);
    await assert.rejects(reader.read(grant, "people.colleague.manager", target), { code: "provider_error" });
    await assert.rejects(reader.read(grant, "people.colleague.directReports", target), { code: "provider_error" });
  }
  assert.equal(stored.size, size);
});
