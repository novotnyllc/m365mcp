import { facetReads, profileSummaries } from "../../src/reads/people-facets.ts";
import { colleagueFacets } from "../../src/people-facets.ts";
import { jpeg } from "./people-jpeg.ts";
import { photoReads } from "../../src/reads/people-photo.ts";
import { photoSize, photoSpecs } from "../../src/people-photo.ts";
import { defineRead } from "../../src/contracts.ts";
import { groupMembership } from "../../src/reads/mail-groups.ts";
import { evidenceReads, extraReads } from "../../src/registry.ts";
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
const reads = [...profileSummaries, ...facetReads, ...photoReads, groupMembership, memberLookup, ...sharedPeopleReads, inboxLookup];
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
  const types: (string | null)[] = [];
  const replies: object[] = [];
  t.mock.method(globalThis, "fetch", async (req: Request) => {
    assert.equal(req.method, "GET");
    const url = new URL(req.url);
    assert.equal(url.origin, "https://graph.microsoft.com");
    requests.push(url);
    types.push(req.headers.get("Content-Type"));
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
  return { reader, grant, requests, replies, rights, select, verify, stored, types };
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

const sizes = ["48x48", "64x64", "96x96", "120x120", "240x240", "360x360", "432x432", "504x504", "648x648"];
const image = () => new Response(jpeg, { headers: { "Content-Type": "image/jpeg" } });
const bytes = { base64: Buffer.from(jpeg).toString("base64"), mediaType: "image/jpeg" };
const dimensions = { width: 48, height: 48 };

test("requested photo sizes are a closed choice and cannot become arbitrary path selectors", async t => {
  const { reader, grant, replies, requests } = setup(t);
  const op = "people.profile.sizedPhoto";
  assert.deepEqual(photoSize.options, sizes);
  for (const size of sizes) {
    replies.push({ ...dimensions, id: "PRIVATE", "@odata.mediaReadLink": "PRIVATE" });
    const page = await reader.read(grant, op, { size });
    assert.deepEqual(page.items, [dimensions]);
    assert.equal(requests.at(-1)?.pathname, "/v1.0/me/photos/" + size);
    assert.equal(requests.at(-1)?.searchParams.get("$select"), "width,height");
  }
  const before = requests.length;
  for (const size of ["48x48/$value", "48x48%2f", "48X48", "640x640", "48x49", 48, member.id]) {
    await assert.rejects(reader.read(grant, op, { size }), { code: "invalid_arguments" });
  }
  assert.equal(requests.length, before);
  for (const change of [{ width: 49 }, { height: 0 }, { width: 1.5 }, { "@odata.type": "#microsoft.graph.message" }]) {
    replies.push({ ...dimensions, ...change });
    await assert.rejects(reader.read(grant, op, { size: "48x48" }), { code: "provider_error" });
  }
});

test("profile photo choices are independently scoped, bound to their reviewed issuer and held offline", () => {
  assert.equal(photoReads.length, 8);
  for (const spec of photoSpecs()) {
    const read = photoReads.find(item => item.operation.op === spec.op);
    assert(read && evidenceReads.includes(read) && !extraReads.includes(read));
    const example = Object.fromEntries(Object.keys(spec.args).map(key => [key, key === "size" ? "48x48" : member.id]));
    const descriptor = { ...spec, label: read.operation.label, example, description: "Image", source: "Profile", terms: "photo" };
    defineRead(descriptor);
    assert.equal(read.transport.scope, spec.target === "me" ? "User.Read" : "ProfilePhoto.Read.All");
    assert.deepEqual(read.right.scopes, [read.transport.scope]);
    assert.deepEqual(JSON.parse(read.transport.preconditions).photoSizes, "size" in spec.args ? sizes : undefined);
    assert.throws(() => defineRead({ ...descriptor, scope: "Group.Read.All" }));
    assert.throws(() => defineRead({ ...descriptor, fields: { id: "id" } }));
    assert.throws(() => defineRead({ ...descriptor, path: "/users/{user-id}/photo" }));
    assert.throws(() => defineRead({ ...descriptor, consumes: { groupId: { kind: "mail.group", from: ["mail.groups.members"] } } }));
  }
});

test("a colleague photo requires the exact protected current member before and after JPEG or metadata", async t => {
  const { reader, grant, replies, requests, rights, select } = setup(t);
  const args = await select();
  const mailbox = await select(member, inboxLookup.operation.op);
  for (const [op, extra, target, expected] of [
    ["people.colleague.sizedPhoto", { size: "64x64" }, "photos/64x64", dimensions],
    ["people.colleague.image", {}, "photo/$value", bytes],
  ] as const) {
    const before = requests.length;
    await assert.rejects(reader.read(grant, op, { ...extra, userId: member.id }));
    await assert.rejects(reader.read(grant, op, { ...extra, ...mailbox }));
    await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(r => r.id !== lookup) }, op, { ...args, ...extra }));
    assert.equal(requests.length, before);
    const reply = () => expected === bytes ? image() : { ...dimensions, id: "PRIVATE" };
    replies.push(member, reply(), member);
    const page = await reader.read(grant, op, { ...args, ...extra });
    assert.deepEqual(page.items, [expected]);
    assert.equal(requests.at(-2)?.pathname, "/v1.0/users/" + member.id + "/" + target);
    assert.deepEqual(rights.slice(-3), [lookup, op, lookup]);
    replies.push(member, reply(), { ...member, accountEnabled: false });
    await assert.rejects(reader.read(grant, op, { ...args, ...extra }));
    replies.push(other);
    await assert.rejects(reader.read(grant, op, { ...args, ...extra }));
  }
});

test("group photos recheck current direct membership on both sides without message rights", async t => {
  const { reader, grant, replies, requests, rights } = setup(t);
  const issuer = groupMembership.operation.op;
  const current = { value: [{ "@odata.type": "#microsoft.graph.group", groupTypes: ["Unified"], id: other.id, displayName: "Example" }] };
  const groupGrant = { ...grant, rights: grant.rights.filter(r => r.id === issuer || r.id.startsWith("people.groups.")) };
  replies.push(current);
  const groupId = ref(await reader.read(groupGrant, issuer, {}));
  for (const [op, path, extra, kind] of [
    ["photo", "/groups/" + other.id + "/photo", {}, "single"],
    ["image", "/groups/" + other.id + "/photo/$value", {}, "image"],
    ["sizedPhoto", "/groups/" + other.id + "/photos/48x48", { size: "48x48" }, "single"],
    ["sizes", "/groups/" + other.id + "/photos", {}, "page"],
    ["joinedSizes", "/users/" + identity.oid + "/joinedGroups/" + other.id + "/photos", {}, "page"],
  ] as const) {
    const operation = "people.groups." + op;
    const args = { groupId, ...extra };
    const before = requests.length;
    await assert.rejects(reader.read(groupGrant, operation, { ...args, groupId: other.id }));
    await assert.rejects(reader.read(groupGrant, operation, { ...args, userId: other.id }));
    for (const name of [issuer, operation]) {
      await assert.rejects(reader.read({ ...groupGrant, rights: groupGrant.rights.filter(item => item.id !== name) }, operation, args));
    }
    assert.equal(requests.length, before);
    const row = { ...dimensions, id: "PRIVATE" };
    const reply = () => kind === "image" ? image() : kind === "page" ? { value: [row] } : row;
    replies.push(current, reply(), current);
    const page = await reader.read(groupGrant, operation, args);
    assert.deepEqual(page.items, [kind === "image" ? bytes : dimensions]);
    assert.deepEqual(rights.slice(-3), [issuer, operation, issuer]);
    assert.deepEqual(requests.slice(-3).map(url => url.pathname), ["/v1.0/me/memberOf", "/v1.0" + path, "/v1.0/me/memberOf"]);
    replies.push(current, reply(), { value: [] });
    await assert.rejects(reader.read(groupGrant, operation, args));
    replies.push({ value: [{ ...current.value[0], groupTypes: [] }] });
    await assert.rejects(reader.read(groupGrant, operation, args));
  }
});

const modified = { lastModifiedDateTime: "2026-08-01T08:00:00Z" };
const tags = { collaborationTags: ["askMeAbout", "ableToMentor"] };
const issuer = { issuedDate: "2026-03-01", issuingAuthority: "Board" };
const display = { displayName: "Example" };
const region = { detail: { type: "business", countryOrRegion: "JP" } };
const service = { service: { name: "Example" } };
const locale = { preferredLanguageTag: { locale: "ja-JP" } };
const labels: Record<string, [object, object]> = {
  skills: [display, { ...tags, proficiency: "expert" }],
  projects: [display, tags],
  interests: [display, tags],
  languages: [display, { spoken: "fullProfessional", written: "limitedWorking", reading: "conversational" }],
  positions: [{ detail: { jobTitle: "Engineer" } },
    { isCurrent: true, detail: { startMonthYear: "2026-08-01", endMonthYear: null } }],
  educationalActivities: [{ institution: display }, { completionMonthYear: "2021-06-01" }],
  certifications: [display, { startDate: null, endDate: null, issuingAuthority: "Board" }],
  awards: [display, { ...issuer, ...modified }],
  patents: [display, { ...issuer, isPending: false }],
  publications: [display, { publishedDate: null, publisher: "Example", ...modified }],
  names: [display, { languageTag: "en", ...modified }],
  account: [locale, { ...locale, ...modified }],
  emails: [{ type: "work" }, { type: "work", ...modified }],
  phones: [{ type: "business" }, { type: "businessFax", ...modified }],
  addresses: [region, { ...region, ...modified }],
  webAccounts: [service, { ...service, ...modified }],
  websites: [display, { ...display, ...modified }],
};

test("each collaboration record requires its own protected selector, the same member and a currently visible entry", async t => {
  const { reader, grant, replies, requests, select, types } = setup(t);
  const peer = await select();
  const another = await select(other);
  const privateData = { webUrl: "PRIVATE", userPrincipalName: "PRIVATE", address: "PRIVATE", number: "PRIVATE",
    manager: "PRIVATE", userId: "PRIVATE", date: "PRIVATE", description: "PRIVATE", notes: "PRIVATE" };
  assert.equal(facetReads.length, 34);
  for (const read of facetReads) {
    assert(evidenceReads.includes(read) && !extraReads.includes(read));
    assert.deepEqual(read.right.scopes, ["User.Read.All"]);
    assert.deepEqual(JSON.parse(read.transport.preconditions).sharedSelect, ["allowedAudiences"]);
  }
  let previous: string | undefined;
  for (const { name, list, item, entity } of colleagueFacets()) {
    const sample = labels[name];
    assert(sample);
    const [label, detail] = sample;
    const row = { id: "LabelId=", "@odata.type": "#microsoft.graph." + entity, allowedAudiences: "organization", ...privateData };
    replies.push(member, { value: [{ ...row, ...label }] }, member);
    const page = await reader.read(grant, list.op, peer);
    assert.equal(types.at(-2), ["names", "account", "skills"].includes(name) ? "application/json" : null);
    const entryId = ref(page);
    assert.deepEqual(page.items, [{ id: entryId, ...label }]);
    const args = { ...peer, entryId };
    const before = requests.length;
    for (const change of [{ entryId: row.id }, another, ...(previous ? [{ entryId: previous }] : [])]) {
      await assert.rejects(reader.read(grant, item.op, { ...args, ...change }));
    }
    for (const key of [lookup, list.op, item.op]) {
      await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(r => r.id !== key) }, item.op, args));
    }
    assert.equal(requests.length, before);
    const record = { ...row, ...detail, allowedAudiences: "everyone" };
    replies.push(member, record, member);
    const result = await reader.read(grant, item.op, args);
    assert.deepEqual(result.items, [{ id: entryId, ...detail }]);
    assert.equal(types.at(-2), ["names", "skills"].includes(name) ? "application/json" : null);
    assert.equal(requests.at(-2)?.pathname, "/beta/users/" + member.id + "/profile/" + name + "/LabelId%3D");
    assert.equal(requests.at(-2)?.searchParams.get("$select"), ["id", ...Object.keys(detail), "allowedAudiences"].join(","));
    for (const invalid of [{ ...record, allowedAudiences: "me" }, { ...record, id: "Other" }]) {
      replies.push(member, invalid, member);
      await assert.rejects(reader.read(grant, item.op, args));
    }
    previous = entryId;
  }
});

test("private audiences, personal channels and identifiers cannot become colleague labels", async t => {
  const { reader, grant, replies, requests, select } = setup(t);
  const peer = await select();
  const defaults = { id: "ExampleEntry", allowedAudiences: "organization", displayName: "Example" };
  for (const [name, invalid] of [
    ["emails", { type: "personal" }], ["phones", { type: "mobile" }],
    ["addresses", { detail: { type: "home", countryOrRegion: "JP" } }],
    ["account", { preferredLanguageTag: { locale: member.mail } }],
    ["websites", { displayName: "https://example.invalid/" }], ["webAccounts", { service: { name: member.mail } }],
    ["names", { displayName: member.id }], ["names", { displayName: defaults.id }], ["names", { displayName: "+15550100123" }],
    ["skills", { allowedAudiences: "family" }], ["skills", { allowedAudiences: "groupMembers" }],
    ["skills", { allowedAudiences: null }], ["skills", { allowedAudiences: "federatedOrganizations" }],
    ["skills", { allowedAudiences: "unknownFutureValue" }], ["skills", { allowedAudiences: undefined }],
    ["skills", { "@odata.type": "#microsoft.graph.user" }], ["skills", { "@removed": {} }],
  ] as const) {
    replies.push(member, { value: [{ ...defaults, ...invalid }] }, member);
    await assert.rejects(reader.read(grant, "people.colleague." + name + ".select", peer));
  }
  replies.push(member, { value: [{ ...defaults, ...region, detail: { ...region.detail, street: "PRIVATE", postalCode: "PRIVATE" } }] }, member);
  const page = await reader.read(grant, "people.colleague.addresses.select", peer);
  assert.deepEqual(page.items, [{ id: ref(page), ...region }]);
  assert.equal(requests.at(-2)?.searchParams.get("$select"), "id,detail,allowedAudiences");
  replies.push(member, { value: [defaults, { ...defaults, id: "Second", allowedAudiences: "me" }] }, member);
  await assert.rejects(reader.read(grant, "people.colleague.skills.select", peer));
  replies.push(member, { value: [defaults] }, member);
  const selected = ref(await reader.read(grant, "people.colleague.skills.select", peer));
  replies.push(member, { ...defaults, collaborationTags: ["PRIVATE"], proficiency: "expert" }, member);
  await assert.rejects(reader.read(grant, "people.colleague.skills.detail", { ...peer, entryId: selected }));
});

test("summary expands only names and skills with no nested continuation, identifiers or hidden peer audiences", async t => {
  const { reader, grant, replies, requests, select, rights, types } = setup(t);
  const selection = await select();
  for (const choice of profileSummaries) {
    assert(evidenceReads.includes(choice) && !extraReads.includes(choice));
    const op = choice.right.id;
    const peer = choice.transport.target === "users";
    const args = peer ? selection : {};
    const audience = peer ? "organization" : "me";
    const name = { displayName: "Sample", allowedAudiences: audience, id: "PRIVATE", first: "PRIVATE" };
    const skill = { displayName: "Writing", allowedAudiences: audience, proficiency: "PRIVATE" };
    const profile = { id: "PRIVATE", names: [name], skills: [skill], notes: [{ displayName: "PRIVATE" }] };
    const submit = (row: object) => {
      replies.push(...(peer ? [member, row, member] : [row]));
      return reader.read(grant, op, args);
    };
    const page = await submit(profile);
    assert.deepEqual(page.items, [{ names: [{ displayName: name.displayName }], skills: [{ displayName: skill.displayName }] }]);
    const url = requests.at(peer ? -2 : -1)!;
    assert.equal(url.pathname, peer ? "/beta/users/" + member.id + "/profile" : "/beta/me/profile");
    const fields = peer ? "displayName,allowedAudiences" : "displayName";
    assert.deepEqual([...url.searchParams], [["$select", "id"], ["$expand", "names($select=" + fields + "),skills($select=" + fields + ")"]]);
    assert.equal(types.at(peer ? -2 : -1), "application/json");
    if (peer) {
      assert.deepEqual(rights.slice(-3), [lookup, op, lookup]);
      assert.deepEqual(types.slice(-3), [null, "application/json", null]);
      for (const allowedAudiences of ["family", "me", undefined]) {
        await assert.rejects(submit({ ...profile, skills: [skill, { ...skill, allowedAudiences }] }));
      }
      replies.push(member, profile, other);
      await assert.rejects(reader.read(grant, op, args));
    }
    for (const patch of [{ "names@odata.nextLink": "PRIVATE" }, { names: Array(11).fill(name) },
      { skills: [{ ...skill, "@removed": {} }] }, { names: [{ ...name, displayName: member.mail }] },
      { skills: null }, { "@odata.type": "#microsoft.graph.user" }]) {
      await assert.rejects(submit({ ...profile, ...patch }));
    }
    const before = requests.length;
    for (const extra of [{ fields: "notes" }, { userId: other.id }, { "$expand": "phones" }]) {
      await assert.rejects(reader.read(grant, op, { ...args, ...extra }));
    }
    assert.equal(requests.length, before);
  }
});
