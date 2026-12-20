import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { baseScopes } from "../../src/mail.ts";
import { reads } from "../../src/reads/people.ts";
import { MailReader, type GraphGrant, type Page } from "../../src/transport.ts";

function setup(t: TestContext) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const records = new Map<string, string>();
  const reader = new MailReader(() => ({
    async get(_, key) { return records.get(key); },
    async put(_, value) {
      const key = String(records.size).padStart(24, "0");
      records.set(key, value);
      return key;
    },
  }), { exec(query, ...params) { return db.prepare(query).all(...params); } }, reads);
  const grant: GraphGrant = {
    identity: { tid: "org", oid: "subject" }, clientId: "app", lineage: "line", generation: 1, revision: 1,
    rev: "rev", policyVersion: "policy", rights: reads.map(read => read.right), recheck() {},
    dispatch(_, prepare) { return prepare("synthetic")(); },
  };
  const calls: Request[] = [];
  let body: unknown;
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    calls.push(request);
    return Response.json(body);
  });
  async function read(op: string, args: object, path: string, select: string, row: object,
    paging: "single" | "page" | "noTop" = "page") {
    const input = { "@odata.id": "PRIVATE", "@odata.type": "PRIVATE", id: "PRIVATE", personalNotes: "PRIVATE",
      photo: "PRIVATE", webUrl: "PRIVATE", members: ["PRIVATE"], body: "PRIVATE", ...row };
    body = paging === "single" ? input : { value: [input] };
    const before = calls.length;
    const name = "people." + op;
    const denied = { ...grant, rights: grant.rights.filter(r => r.id !== name) };
    await assert.rejects(reader.read(denied, name, args), { code: "unavailable" });
    await assert.rejects(reader.read(grant, name, { ...args, userId: "other" }), { code: "invalid_arguments" });
    assert.equal(calls.length, before);
    const page = await reader.read(grant, name, args);
    assert.equal(calls.length, before + 1);
    const request = calls[before];
    assert.ok(request);
    assert.equal(request.method, "GET");
    const url = new URL(request.url);
    assert.equal(url.origin + url.pathname, "https://graph.microsoft.com/" + path);
    assert.deepEqual([...url.searchParams], paging === "page" ? [["$select", select], ["$top", "5"]] : [["$select", select]]);
    assert.doesNotMatch(JSON.stringify(page), /PRIVATE|@odata|Raw[A-Z]/);
    return page;
  }
  return { grant, reader, read, calls, respond(value: unknown) { body = value; } };
}

function ref(page: Page) {
  const id = page.items[0]?.id;
  assert.ok(typeof id === "string");
  assert.match(id, /^ref_/);
  return id;
}

const summary = { id: "RawContact=", displayName: "Example", companyName: null };
const detail = { ...summary, jobTitle: null, emailAddresses: [{ address: "work@example.invalid" }],
  businessPhones: [], mobilePhone: null };
const extra = { ...detail, emailAddresses: [{ ...detail.emailAddresses[0], name: "PRIVATE" }] };
const columns = "id,displayName,companyName";
const detailColumns = columns + ",jobTitle,emailAddresses,businessPhones,mobilePhone";
const dimensions = { width: 96, height: 96 };
const folder = { id: "RawFolder=", displayName: "Projects" };
const folderColumns = "id,displayName,wellKnownName";

test("personal contacts expose only approved fields and use a separate photo right", async t => {
  const { read, reader, grant, calls, respond } = setup(t);
  const contactId = ref(await read("contacts.list", {}, "v1.0/me/contacts", columns, summary));
  const path = "v1.0/me/contacts/RawContact%3D";
  const result = await read("contacts.get", { contactId }, path, detailColumns, extra, "single");
  assert.deepEqual(result.items, [{ ...detail, id: contactId }]);
  const photo = await read("contacts.photo", { contactId }, path + "/photo", "width,height", dimensions, "single");
  assert.deepEqual(photo.items, [dimensions]);
  await assert.rejects(reader.read(grant, "people.contacts.get", { contactId: summary.id }), { code: "invalid_arguments" });
  const revoked = { ...grant, rights: grant.rights.filter(r => r.id !== "people.contacts.list") };
  await assert.rejects(reader.read(revoked, "people.contacts.photo", { contactId }));
  assert.equal(calls.length, 3);
  respond({ ...detail, id: "OtherContact" });
  await assert.rejects(reader.read(grant, "people.contacts.get", { contactId }), { code: "provider_error" });
});

test("contact and photo reads require the original folder, reference kind and signed-in grant", async t => {
  const { read, reader, grant, calls, respond } = setup(t);
  const folders = "beta/me/contactFolders";
  const folderId = ref(await read("contacts.folders", {}, folders, folderColumns, folder));
  const other = ref(await read("contacts.folders", {}, folders, folderColumns, { ...folder, id: "Other" }));
  const marked = { ...folder, wellKnownName: "contacts" };
  const current = await read("contacts.folder", { folderId }, folders + "/RawFolder%3D", folderColumns, marked, "single");
  assert.deepEqual(current.items, [{ ...marked, id: folderId }]);
  const path = "v1.0/me/contactFolders/RawFolder%3D";
  const parentFolderId = folder.id;
  const child = await read("contacts.childFolders", { folderId }, path + "/childFolders", "displayName,parentFolderId",
    { parentFolderId, displayName: "Child" });
  assert.deepEqual(child.items, [{ displayName: "Child" }]);
  const page = await read("contacts.inFolder", { folderId }, path + "/contacts", columns + ",parentFolderId",
    { ...summary, parentFolderId });
  const contactId = ref(page);
  const args = { folderId, contactId };
  const item = "v1.0/me/contactfolders/RawFolder%3D/contacts/RawContact%3D";
  const contact = await read("contacts.folderContact", args, item, detailColumns + ",parentFolderId",
    { ...extra, parentFolderId }, "single");
  assert.deepEqual(contact.items, [{ ...detail, id: contactId }]);
  await read("contacts.folderPhoto", args, item + "/photo", "width,height", dimensions, "single");
  const before = calls.length;
  await assert.rejects(reader.read(grant, "people.contacts.folderPhoto", { ...args, folderId: other }));
  await assert.rejects(reader.read(grant, "people.contacts.get", { contactId }));
  await assert.rejects(reader.read({ ...grant, generation: 2 }, "people.contacts.folderContact", args));
  assert.equal(calls.length, before);
  respond({ ...detail, parentFolderId: "Other" });
  await assert.rejects(reader.read(grant, "people.contacts.folderContact", args), { code: "provider_error" });
  respond({ value: [{ ...summary, parentFolderId: "Other" }] });
  await assert.rejects(reader.read(grant, "people.contacts.inFolder", { folderId }), { code: "provider_error" });
});

test("distribution list references never grant member access or contact access", async t => {
  const { read, reader, grant, calls } = setup(t);
  const path = "v1.0/me/distributionLists";
  const list = { id: "RawList=", displayName: "Group" };
  const listId = ref(await read("lists.list", {}, path, "id,displayName", list));
  const result = await read("lists.get", { listId }, path + "/RawList%3D", "id,displayName,lastModifiedDateTime",
    { ...list, lastModifiedDateTime: "2030-01-01T00:00:00Z" }, "single");
  assert.equal(result.items[0]?.id, listId);
  await assert.rejects(reader.read(grant, "people.contacts.get", { contactId: listId }));
  assert.equal(calls.length, 2);
});

test("suggested addresses, directory relationships and profile details have distinct permissions", async t => {
  const { read, grant, reader, calls, respond } = setup(t);
  assert.deepEqual(baseScopes, ["User.Read"]);
  for (const { right } of reads) {
    const scope = right.id === "people.reporting.directReports" ? "User.ReadBasic.All"
      : right.id === "people.reporting.manager" ? "User.Read.All"
      : right.id.startsWith("people.profile.") ? "User.Read"
      : right.id === "people.suggestions.list" ? "People.Read" : "Contacts.Read";
    assert.deepEqual(right.scopes, [scope]);
  }
  const person = { displayName: "Example", companyName: null, jobTitle: null };
  const address = "example@example.invalid";
  const suggestions = await read("suggestions.list", {}, "v1.0/me/people", "displayName,companyName,jobTitle,scoredEmailAddresses",
    { ...person, scoredEmailAddresses: [{ address, relevanceScore: "PRIVATE", selectionLikelihood: "PRIVATE" }] });
  assert.deepEqual(suggestions.items, [{ ...person, scoredEmailAddresses: [{ address }] }]);
  const colleague = { displayName: "Example", mail: address };
  await read("reporting.manager", {}, "v1.0/me/manager", "displayName,mail", colleague, "single");
  await read("reporting.directReports", {}, "v1.0/me/directReports", "displayName,mail", colleague, "noTop");
  await assert.rejects(reader.read(grant, "people.reporting.directReports", { limit: 20 }), { code: "invalid_arguments" });
  assert.equal(calls.length, 3);
  respond({ value: Array(11).fill(colleague) });
  await assert.rejects(reader.read(grant, "people.reporting.directReports", {}), { code: "too_large" });
  await read("profile.photo", {}, "v1.0/me/photo", "width,height", dimensions, "single");
  await read("profile.sizes", {}, "v1.0/me/photos", "width,height", dimensions);
  await read("profile.skills", {}, "beta/me/profile/skills", "displayName,proficiency",
    { displayName: "Design", proficiency: "advancedProfessional" });
  await read("profile.languages", {}, "beta/me/profile/languages", "displayName,tag", { displayName: "Spanish", tag: "es" });
});
