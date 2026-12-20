import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { baseScopes } from "../../src/mail.ts";
import { contactDetails, reads as personal } from "../../src/reads/people.ts";
import { profileReads, profileSelectors, profileVisibility } from "../../src/reads/people-profile.ts";
import { MailReader, type GraphGrant, type Page } from "../../src/transport.ts";

const reads = [...personal, ...contactDetails, ...profileReads, ...profileSelectors, ...profileVisibility];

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
    return body instanceof Response ? body : Response.json(body);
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
const folder = { id: "RawFolder=", displayName: "Projects", wellKnownName: null };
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
  const current = await read("contacts.folder", { folderId }, folders + "/RawFolder%3D", folderColumns, folder, "single");
  assert.deepEqual(current.items, [{ displayName: folder.displayName, id: folderId }]);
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
    const scope = ["people.reporting.directReports", "people.directory.lookup"].includes(right.id) ? "User.ReadBasic.All"
      : right.id === "people.reporting.manager" ? "User.Read.All"
      : right.id.startsWith("people.profile.") ? "User.Read"
      : right.id.startsWith("people.suggestions.") ? "People.Read" : "Contacts.Read";
    assert.deepEqual(right.scopes, [scope]);
  }
  const person = { displayName: "Example", companyName: null, jobTitle: null };
  const address = "example@example.invalid";
  const suggestions = await read("suggestions.list", {}, "v1.0/me/people", "displayName,companyName,jobTitle,scoredEmailAddresses",
    { ...person, scoredEmailAddresses: [{ address, relevanceScore: "PRIVATE", selectionLikelihood: "PRIVATE" }] });
  assert.deepEqual(suggestions.items, [{ ...person, scoredEmailAddresses: [{ address }] }]);
  const label = { displayName: "Example", mail: address };
  const colleague = { ...label, "@odata.type": "#microsoft.graph.user", id: crypto.randomUUID() };
  const manager = await read("reporting.manager", {}, "v1.0/me/manager", "displayName,mail", colleague, "single");
  const reports = await read("reporting.directReports", {}, "v1.0/me/directReports", "displayName,mail", colleague, "noTop");
  assert.deepEqual(manager.items, [label]);
  assert.deepEqual(reports.items, [label]);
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

test("directory lookup requires one exact work address and checks every returned row", async t => {
  const { reader, grant, calls, respond } = setup(t);
  const op = "people.directory.lookup";
  const email = "pat+lab@example.invalid";
  for (const args of [{}, { email: "" }, { email: "pat" }, { email: "*" }, { email: [email] },
    { email: "mail eq null" }, { email: email + "' or true" }, { email, expand: "manager" }, { email, userId: "user" }]) {
    await assert.rejects(reader.read(grant, op, args), { code: "invalid_arguments" });
  }
  await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(r => r.id !== op) }, op, { email }),
    { code: "unavailable" });
  assert.equal(calls.length, 0);
  const match = { mail: email, displayName: "Pat" };
  respond({ value: [{ ...match, userPrincipalName: "PRIVATE", id: "PRIVATE", "@odata.id": "PRIVATE" }] });
  assert.deepEqual((await reader.read(grant, op, { email })).items, [match]);
  const [request] = calls;
  assert.ok(request);
  assert.equal(request.method, "GET");
  const url = new URL(request.url);
  assert.equal(url.origin + url.pathname, "https://graph.microsoft.com/v1.0/users");
  assert.deepEqual([...url.searchParams], [["$select", "displayName,mail"], ["$top", "5"], ["$filter", "mail eq '" + email + "'"]]);
  respond({ value: [match, { mail: "unrelated@example.invalid", displayName: "Other" }] });
  await assert.rejects(reader.read(grant, op, { email }), { code: "provider_error" });
});

test("the default folder cannot supply a custom-folder reference, even with a localized name", async t => {
  const { reader, grant, respond } = setup(t);
  const listed = "people.contacts.folders";
  const marked = { ...folder, id: "Default", wellKnownName: "contacts" };
  respond({ value: [marked, { ...folder, displayName: "Contacts" }] });
  const page = await reader.read(grant, listed, {});
  const folderId = ref(page);
  assert.deepEqual(page.items, [{ id: folderId, displayName: "Contacts" }]);
  respond({ value: [{ id: "Unknown", displayName: "Projects" }] });
  await assert.rejects(reader.read(grant, listed, {}), { code: "provider_error" });
  respond({ ...folder, wellKnownName: "contacts" });
  await assert.rejects(reader.read(grant, "people.contacts.folder", { folderId }), { code: "provider_error" });
});

// One grayscale pixel, a single quantization table and one DC/AC symbol each.
const jpeg = Uint8Array.from([
  0xff, 0xd8, 0xff, 0xdb, 0, 67, 0, ...Array(64).fill(1),
  0xff, 0xc0, 0, 11, 8, 0, 1, 0, 1, 1, 1, 0x11, 0,
  0xff, 0xc4, 0, 38, 0, 1, ...Array(16).fill(0), 0x10, 1, ...Array(16).fill(0),
  0xff, 0xda, 0, 8, 1, 1, 0, 0, 63, 0, 0x3f, 0xff, 0xd9,
]);

test("photo bytes require separate rights and exact original references, and reject oversized or non-JPEG data", async t => {
  const { read, reader, grant, calls, respond } = setup(t);
  const contactId = ref(await read("contacts.list", {}, "v1.0/me/contacts", columns, summary));
  const folderId = ref(await read("contacts.folders", {}, "beta/me/contactFolders", folderColumns, folder));
  const folderContact = ref(await read("contacts.inFolder", { folderId }, "v1.0/me/contactFolders/RawFolder%3D/contacts",
    columns + ",parentFolderId", { ...summary, parentFolderId: folder.id }));
  const examples: [string, object, string][] = [
    ["people.profile.image", {}, "/me/photo/$value"],
    ["people.contacts.image", { contactId }, "/me/contacts/RawContact%3D/photo/$value"],
    ["people.contacts.folderImage", { folderId, contactId: folderContact },
      "/me/contactfolders/RawFolder%3D/contacts/RawContact%3D/photo/$value"],
  ];
  const headers = { "Content-Type": "image/jpeg" };
  for (const [op, args, path] of examples) {
    const before = calls.length;
    const denied = { ...grant, rights: grant.rights.filter(right => right.id !== op) };
    await assert.rejects(reader.read(denied, op, args), { code: "unavailable" });
    await assert.rejects(reader.read(grant, op, { ...args, url: "https://example.invalid/" }), { code: "invalid_arguments" });
    assert.equal(calls.length, before);
    respond(new Response(jpeg, { headers }));
    const page = await reader.read(grant, op, args);
    assert.deepEqual(page, { complete: true, items: [{ base64: Buffer.from(jpeg).toString("base64"), mediaType: "image/jpeg" }] });
    assert.equal(calls[before]?.method, "GET");
    assert.equal(calls[before]?.url, "https://graph.microsoft.com/v1.0" + path);
  }
  const before = calls.length;
  await assert.rejects(reader.read(grant, "people.contacts.folderImage", { folderId, contactId }));
  await assert.rejects(reader.read(grant, "people.contacts.image", { contactId: folderContact }));
  assert.equal(calls.length, before);
  for (const response of [
    new Response(jpeg, { headers: { "Content-Type": "image/png" } }),
    new Response(new Uint8Array(10001), { headers }),
    new Response("invalid", { headers }),
  ]) {
    respond(response);
    await assert.rejects(reader.read(grant, "people.profile.image", {}));
  }
});

test("work profile reads keep metadata separate from notes, authors, IDs and nested links", async t => {
  const { read } = setup(t);
  const label = { displayName: "Example" };
  const issued = { ...label, issuedDate: null, issuingAuthority: "Example" };
  for (const [op, path, select, expected] of [
    ["names", "names", "displayName,languageTag", { ...label, languageTag: "es" }],
    ["emails", "emails", "address,type", { address: "work@example.invalid", type: "work" }],
    ["phones", "phones", "number,type", { number: "555-0100", type: "business" }],
    ["projects", "projects", "displayName", label],
    ["interests", "interests", "displayName", label],
    ["certifications", "certifications", "displayName,issuedDate,issuingAuthority", issued],
    ["awards", "awards", "displayName,issuedDate,issuingAuthority", issued],
    ["patents", "patents", "displayName,isPending,issuedDate", { ...label, isPending: true, issuedDate: null }],
    ["publications", "publications", "displayName,publishedDate,publisher", { ...label, publishedDate: null, publisher: null }],
  ] as const) {
    const result = await read("profile." + op, {}, "beta/me/profile/" + path, select, {
      ...expected, createdBy: { id: "PRIVATE" }, inference: "PRIVATE", colleagues: ["PRIVATE"],
      description: "PRIVATE", certificationId: "PRIVATE", notes: "PRIVATE",
    });
    assert.deepEqual(result.items, [expected]);
  }
  const positions = await read("profile.positions", {}, "beta/me/profile/positions", "isCurrent,detail", {
    isCurrent: true, manager: "PRIVATE", detail: {
      jobTitle: "Editor", employeeId: "PRIVATE", company: { ...label, address: "PRIVATE", webUrl: "PRIVATE" },
    },
  });
  assert.deepEqual(positions.items, [{ isCurrent: true, detail: { jobTitle: "Editor", company: label } }]);
  const education = await read("profile.education", {}, "beta/me/profile/educationalActivities", "institution,program", {
    institution: { ...label, webUrl: "PRIVATE" }, program: { ...label, grade: "PRIVATE", notes: "PRIVATE" },
  });
  assert.deepEqual(education.items, [{ institution: label, program: label }]);
});

test("signed-in profile entries use protected references to check recorded audiences without note bodies or account IDs", async t => {
  const { read, grant, reader, calls, respond } = setup(t);
  const address = { type: "home", city: "Example", state: null, countryOrRegion: "ES" };
  const saved = { allowedAudiences: "me", lastModifiedDateTime: "2026-09-27T12:00:00Z" };
  const title = { displayName: "Example" };
  const privateFields = {
    id: "RawEntry=", ageGroup: "PRIVATE", userPrincipalName: "PRIVATE", userId: "PRIVATE", createdBy: { id: "PRIVATE" },
    detail: { content: "PRIVATE" }, webUrl: "PRIVATE", description: "PRIVATE", statusMessage: "PRIVATE", lastModifiedBy: "PRIVATE",
  };
  let prior: string | undefined;
  for (const [name, select, wire, expected] of [
    ["account", "countryCode,userPersona", { countryCode: "ES", userPersona: null }, { countryCode: "ES", userPersona: null }],
    ["addresses", "displayName,detail", { ...title, detail: { ...address, street: "PRIVATE", postalCode: "PRIVATE" } },
      { ...title, detail: address }],
    ["anniversaries", "type,date", { type: "birthday", date: "2001-01-01" }, { type: "birthday", date: "2001-01-01" }],
    ["notes", "displayName", title, title],
    ["webAccounts", "service", { service: { name: "Example", webUrl: "PRIVATE" } }, { service: { name: "Example" } }],
    ["websites", "displayName", { ...title, categories: ["PRIVATE"] }, title],
  ] as const) {
    const op = "profile." + name;
    const path = "beta/me/profile/" + name;
    const page = await read(op, {}, path, "id," + select, { ...privateFields, ...wire });
    const entryId = ref(page);
    assert.deepEqual(page.items, [{ id: entryId, ...expected }]);
    const check = op + ".visibility";
    const current = await read(check, { entryId }, path + "/RawEntry%3D", "id,allowedAudiences,lastModifiedDateTime",
      { ...privateFields, ...wire, ...saved }, "single");
    assert.deepEqual(current.items, [{ id: entryId, ...saved }]);
    const before = calls.length;
    const removed = { ...grant, rights: grant.rights.filter(r => r.id !== "people." + op) };
    await assert.rejects(reader.read(removed, "people." + check, { entryId }));
    await assert.rejects(reader.read(grant, "people." + check, { entryId: privateFields.id }));
    if (prior) await assert.rejects(reader.read(grant, "people." + check, { entryId: prior }));
    assert.equal(calls.length, before);
    respond({ id: "Other", ...saved });
    await assert.rejects(reader.read(grant, "people." + check, { entryId }), { code: "provider_error" });
    prior = entryId;
  }
});

test("profile selectors use independent grants and never accept an ordinary list or different facet as an issuer", async t => {
  const { reader, grant, calls, read } = setup(t);
  const display = { displayName: "Example" };
  const address = { type: "other" };
  const saved = { allowedAudiences: "organization", lastModifiedDateTime: null };
  let other: string | undefined;
  for (const [name, path, expected] of [
    ["names", "names", display], ["emails", "emails", address], ["phones", "phones", address],
    ["positions", "positions", { detail: { jobTitle: "Editor" } }],
    ["education", "educationalActivities", { institution: display }], ["projects", "projects", display],
    ["certifications", "certifications", display], ["awards", "awards", display], ["interests", "interests", display],
    ["patents", "patents", display], ["publications", "publications", display],
    ["skills", "skills", display], ["languages", "languages", display],
  ] as const) {
    const producer = "profile." + name + ".select";
    const check = "profile." + name + ".visibility";
    const endpoint = "beta/me/profile/" + path;
    const legacy = personal.find(contract => contract.right.id === "people.profile." + name);
    assert(legacy && !JSON.parse(legacy.transport.preconditions).produces);
    const original = { ...grant, rights: [legacy.right] };
    const before = calls.length;
    await assert.rejects(reader.read(original, "people." + producer, {}), { code: "unavailable" });
    assert.equal(calls.length, before);
    const row = { id: "RawItem=", ...expected, address: "PRIVATE", number: "PRIVATE", description: "PRIVATE" };
    const result = await read(producer, {}, endpoint, "id," + Object.keys(expected).join(","), row);
    const entryId = ref(result);
    assert.deepEqual(result.items, [{ id: entryId, ...expected }]);
    const item = await read(check, { entryId }, endpoint + "/RawItem%3D", "id,allowedAudiences,lastModifiedDateTime",
      { ...row, ...saved }, "single");
    assert.deepEqual(item.items, [{ id: entryId, ...saved }]);
    const removed = { ...grant, rights: grant.rights.filter(r => r.id !== "people." + producer) };
    await assert.rejects(reader.read(removed, "people." + check, { entryId }), { code: "unavailable" });
    if (other) await assert.rejects(reader.read(grant, "people." + check, { entryId: other }));
    assert.equal(calls.length, before + 2);
    other = entryId;
  }
});

test("favorite markers and contact follow-ups preserve their source and protected folder", async t => {
  const { read, reader, grant, respond } = setup(t);
  const favorite = { displayName: "Example", mailboxType: "GroupMailbox", isFavorite: false };
  const suggested = await read("suggestions.favorites", {}, "beta/me/people", "displayName,mailboxType,isFavorite",
    { ...favorite, emailAddresses: [{ address: "PRIVATE" }], sources: ["PRIVATE"] });
  assert.deepEqual(suggested.items, [favorite]);

  const flag = { flagStatus: "flagged", dueDateTime: { dateTime: "2026-08-02T15:00:00", timeZone: "UTC" } };
  const contactId = ref(await read("contacts.list", {}, "v1.0/me/contacts", columns, summary));
  const personal = await read("contacts.followUp", { contactId }, "beta/me/contacts/RawContact%3D", "id,flag",
    { ...extra, flag: { ...flag, completedDateTime: "PRIVATE" } }, "single");
  assert.deepEqual(personal.items, [{ id: contactId, flag }]);

  const folderId = ref(await read("contacts.folders", {}, "beta/me/contactFolders", folderColumns, folder));
  const row = { ...summary, parentFolderId: folder.id, flag: null };
  const folderContact = ref(await read("contacts.inFolder", { folderId }, "v1.0/me/contactFolders/RawFolder%3D/contacts",
    columns + ",parentFolderId", row));
  const target = { contactId: folderContact, folderId };
  const selected = await read("contacts.folderFollowUp", target, "beta/me/contactfolders/RawFolder%3D/contacts/RawContact%3D",
    "id,flag,parentFolderId", row, "single");
  assert.deepEqual(selected.items, [{ id: folderContact, flag: null }]);
  respond({ ...row, parentFolderId: "Moved" });
  await assert.rejects(reader.read(grant, "people.contacts.folderFollowUp", target), { code: "provider_error" });
  await assert.rejects(reader.read(grant, "people.contacts.followUp", { contactId: folderContact }));
  await assert.rejects(reader.read(grant, "people.contacts.folderFollowUp", { contactId, folderId }));
});

test("reporting labels require explicit user evidence and never authorize another target", async t => {
  const { reader, grant, respond } = setup(t);
  const label = { displayName: "Name", mail: null };
  const user = { ...label, "@odata.type": "#microsoft.graph.user", id: crypto.randomUUID() };
  const omitted = [label, { ...user, "@odata.type": "#microsoft.graph.orgContact" },
    { ...user, "@removed": {} }, { ...user, displayName: null }];
  for (const row of omitted) {
    respond(row);
    await assert.rejects(reader.read(grant, "people.reporting.manager", {}), { code: "unavailable" });
  }
  const op = "people.reporting.directReports";
  const next = new URL("https://graph.microsoft.com/v1.0/me/directReports");
  next.searchParams.set("$select", "displayName,mail");
  next.searchParams.set("$skiptoken", "more");
  respond({ value: omitted, "@odata.nextLink": next.href });
  const page = await reader.read(grant, op, {});
  assert.deepEqual(page.items, []);
  assert.ok(page.cursor && !page.complete);
  respond({ value: [...omitted, user], "@odata.count": 20 });
  assert.deepEqual(await reader.read(grant, op, {}, page.cursor), { items: [label], complete: true });
});
