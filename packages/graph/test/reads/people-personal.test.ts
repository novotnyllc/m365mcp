import { jpeg } from "./people-jpeg.ts";
import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { defineRead } from "../../src/contracts.ts";
import { personalPeopleSpecs } from "../../src/personal-people.ts";
import { personalPeopleReads } from "../../src/reads/people-personal.ts";
import { reads } from "../../src/reads/people.ts";
import { evidenceReads, extraReads } from "../../src/registry.ts";
import { referencePattern } from "../../src/references.ts";
import { MailReader, pageExpiry, type GraphGrant } from "../../src/transport.ts";

const contracts = [...reads, ...personalPeopleReads];
const identity = { tid: crypto.randomUUID(), oid: crypto.randomUUID() };
const root = "https://graph.microsoft.com/v1.0/";
const me = "users/" + identity.oid;
const folder = { id: "RAWfolder=", displayName: "Projects", wellKnownName: null };
const changed = { id: "RAWitem=", displayName: "Example", lastModifiedDateTime: "2026-01-01T10:00:00Z" };
const work = { ...changed, companyName: "Example Co", jobTitle: "Engineer", department: "Research" };

function setup(t: TestContext) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const records = new Map<string, string>();
  const reader = new MailReader(() => ({
    async get(_, key) { return records.get(key); },
    async put(_, value, _until, check) {
      check();
      const key = crypto.randomUUID();
      records.set(key, value);
      return key;
    },
  }), { exec(query, ...args) { return db.prepare(query).all(...args); } }, contracts);
  const grant: GraphGrant = {
    identity, clientId: "app", lineage: "current", generation: 1, revision: 1, rev: "rev", policyVersion: "one",
    rights: contracts.map(read => read.right), recheck() {}, dispatch(_, prepare) { return prepare("synthetic")(); },
  };
  const calls: Request[] = [];
  let body: unknown;
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    calls.push(request);
    assert.equal(request.method, "GET");
    assert.equal(request.body, null);
    return body instanceof Response ? body : Response.json(body);
  });
  async function read(name: string, args: object, response: unknown, cursor?: string) {
    body = response;
    const page = await reader.read(grant, "people." + name, args, cursor);
    assert.doesNotMatch(JSON.stringify(page), /RAW|SECRET|@odata|graph.microsoft/);
    return page;
  }
  async function pick(name: string, args: object, item: object) {
    const page = await read(name, args, { value: [{ ...item, personalNotes: "SECRET" }] });
    const id = page.items[0]?.id;
    assert(typeof id === "string" && referencePattern.test(id));
    return id;
  }
  return { reader, grant, calls, read, pick };
}

test("each personal adapter pins its target, scope, projection and selector source and eligibility", () => {
  assert.equal(personalPeopleReads.length, 26);
  for (const spec of personalPeopleSpecs()) {
    const item = personalPeopleReads.find(r => r.right.id === spec.op);
    assert(item && evidenceReads.includes(item));
    assert.equal(extraReads.includes(item), !["people.contacts.childCompanies", "people.contacts.childCategories"].includes(item.right.id));
    assert.deepEqual(item.right.scopes, [spec.op === "people.personal.suggestions" ? "People.Read" : "Contacts.Read"]);
    const example = "args" in spec ? Object.fromEntries(Object.keys(spec.args).map(key => [key, "example="])) : {};
    const descriptor = { ...spec, label: item.operation.label, source: "Outlook", terms: "contact", description: "contact", example };
    defineRead(descriptor);
    assert.throws(() => defineRead({ ...descriptor, scope: "Contacts.Read.Shared" }));
    assert.throws(() => defineRead({ ...descriptor, fields: { ...spec.fields, personalNotes: "string" } }));
    assert.throws(() => defineRead({ ...descriptor, path: spec.path + "/extensions" }));
    assert.throws(() => item.plan({ ...example, userId: crypto.randomUUID() }, identity));
    if (spec.target === "users") {
      assert.throws(() => item.plan(example));
      assert.throws(() => item.plan(example, { ...identity, tid: "invalid" }));
      assert.equal(item.plan(example, identity).url.pathname.split("/")[3], identity.oid);
      assert.equal(JSON.parse(item.transport.preconditions).ownPeople, true);
      assert("ownPeople" in descriptor);
      const { ownPeople: _own, ...missing } = descriptor;
      assert.throws(() => defineRead(missing));
    }
  }
});

test("name-only folder selections and personal lists cannot open contacts or supply custom folder selectors", async t => {
  const { read, pick, reader, grant, calls } = setup(t);
  const names = await read("contacts.folderNames", {}, { value: [folder] });
  assert.deepEqual(names.items, [{ displayName: folder.displayName }]);
  const folderId = await pick("personal.folders", {}, folder);
  const checked = await read("personal.folder", { folderId }, folder);
  assert.deepEqual(checked.items, [{ id: folderId, displayName: folder.displayName }]);
  const listId = await pick("personal.lists", {}, changed);
  const result = await read("personal.list", { listId }, { ...changed, categories: ["Personal"], members: ["SECRET"] });
  assert.deepEqual(result.items, [{ id: listId, displayName: changed.displayName, categories: ["Personal"] }]);
  const before = calls.length;
  for (const id of [folderId, listId, folder.id]) {
    for (const op of ["personal.inFolder", "personal.children", "personal.changes", "contacts.categories", "contacts.changes"]) {
      await assert.rejects(reader.read(grant, "people." + op, { folderId: id }));
    }
  }
  assert.equal(calls.length, before);
  const suggestions = await read("personal.suggestions", {}, { value: [{ ...work, scoredEmailAddresses: ["SECRET"] }] });
  assert.deepEqual(suggestions.items, [{ displayName: work.displayName, companyName: work.companyName }]);
});

test("nested contacts require both original ancestors, exact returned parent and retained rights", async t => {
  const { read, pick, reader, grant, calls } = setup(t);
  const folderId = await pick("contacts.folders", {}, folder);
  const other = await pick("contacts.folders", {}, { ...folder, id: "RAWother=" });
  const parentFolderId = folder.id;
  const child = { id: "RAWchild=", displayName: "Team", parentFolderId };
  const childId = await pick("personal.children", { folderId }, child);
  const sibling = await pick("personal.children", { folderId }, { ...child, id: "RAWsibling=" });
  const item = { ...work, parentFolderId: child.id, emailAddresses: ["SECRET"] };
  const contactId = await pick("personal.childContacts", { folderId, childId }, item);
  const args = { folderId, childId, contactId };
  const page = await read("personal.childContact", args, item);
  const url = new URL(calls.at(-1)!.url);
  assert.equal(url.pathname, "/v1.0/" + me + "/contactFolders/RAWfolder%3D/childFolders/RAWchild%3D/contacts/RAWitem%3D");
  assert.equal(url.searchParams.get("$select"), "id,displayName,companyName,jobTitle,department,parentFolderId");
  assert.deepEqual(page.items, [{ id: contactId, displayName: work.displayName,
    companyName: work.companyName, jobTitle: work.jobTitle, department: work.department }]);
  const companies = await pick("contacts.childCompanies", { folderId, childId }, item);
  const categoryArgs = { ...args, contactId: companies };
  const categories = await read("contacts.childCategories", categoryArgs, { ...item, categories: ["Business"] });
  assert.equal(new URL(calls.at(-1)!.url).pathname,
    "/v1.0/me/contactFolders/RAWfolder%3D/childFolders/RAWchild%3D/contacts/RAWitem%3D");
  assert.deepEqual(categories.items, [{ id: companies, displayName: work.displayName, categories: ["Business"] }]);
  const before = calls.length;
  const op = "people.personal.childContact";
  await assert.rejects(reader.read(grant, op, categoryArgs));
  await assert.rejects(reader.read(grant, "people.contacts.childCategories", args));
  await assert.rejects(reader.read(grant, "people.contacts.childCategories", { ...categoryArgs, childId: sibling }));
  for (const change of [{ folderId: other }, { childId: sibling }, { contactId: childId }]) {
    await assert.rejects(reader.read(grant, op, { ...args, ...change }));
  }
  for (const right of [op, "people.contacts.folders", "people.personal.children", "people.personal.childContacts"]) {
    await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(r => r.id !== right) }, op, args));
  }
  assert.equal(calls.length, before);
  await assert.rejects(read("personal.childContact", args, { ...item, parentFolderId }));
  await assert.rejects(read("personal.childContacts", { folderId, childId }, { value: [{ ...item, parentFolderId }] }));
  await assert.rejects(read("personal.children", { folderId }, { value: [{ ...child, parentFolderId: "other" }] }));
  await assert.rejects(read("personal.childContact", args, { ...item, id: "other" }));
});

test("contact images stay bound to the selected personal folder and retain the bounded JPEG checks", async t => {
  const { read, pick, reader, grant, calls } = setup(t);
  const folderId = await pick("contacts.folders", {}, folder);
  const parentFolderId = folder.id;
  const row = { ...work, parentFolderId, categories: ["Team"] };
  const contactId = await pick("personal.contacts", {}, changed);
  const nested = await pick("personal.inFolder", { folderId }, row);
  const selection = { folderId, contactId: nested };
  await read("contacts.folderName", { folderId }, folder);
  await read("contacts.categories", { folderId }, { value: [row] });
  await read("personal.roles", { folderId }, { value: [row] });
  await read("personal.folderContact", selection, row);
  await read("personal.contact", { contactId }, work);
  const before = calls.length;
  await assert.rejects(reader.read(grant, "people.personal.folderImage", { folderId, contactId }));
  await assert.rejects(reader.read(grant, "people.personal.image", { contactId: nested }));
  await assert.rejects(reader.read(grant, "people.contacts.image", { contactId }));
  assert.equal(calls.length, before);
  for (const [name, image, args, path] of [
    ["personal.photo", "personal.image", { contactId }, "/contacts/RAWitem%3D/photo"],
    ["personal.folderPhoto", "personal.folderImage", selection, "/contactfolders/RAWfolder%3D/contacts/RAWitem%3D/photo"],
  ] as const) {
    const photo = await read(name, args, { width: 48, height: 48, id: "RAWphoto" });
    assert.deepEqual(photo.items, [{ width: 48, height: 48 }]);
    const headers = { "Content-Type": "image/jpeg" };
    const result = await read(image, args, new Response(jpeg, { headers }));
    assert.equal(calls.at(-1)?.url, root + me + path + "/$value");
    assert.deepEqual(result.items, [{ base64: Buffer.from(jpeg).toString("base64"), mediaType: "image/jpeg" }]);
    await assert.rejects(read(image, args, new Response(new Uint8Array(10001), { headers })));
  }
});

for (const [name, owner] of [["contacts", "me"], ["personal", me]] as const) {
  test(name + " folder photos require the same owner, folder, issuer and current grants", async t => {
    const { reader, grant, calls, read, pick } = setup(t);
    const folderId = await pick("contacts.folders", {}, folder);
    const other = await pick("contacts.folders", {}, { ...folder, id: "RAWother=" });
    const issuer = name + ".inFolder";
    for (const parentFolderId of [undefined, "RAWother="]) {
      await assert.rejects(pick(issuer, { folderId }, { ...work, parentFolderId }), { code: "provider_error" });
    }
    const contactId = await pick(issuer, { folderId }, { ...work, parentFolderId: folder.id });
    const args = { folderId, contactId };
    const alternate = await pick((name === "contacts" ? "personal" : "contacts") + ".inFolder",
      { folderId }, { ...work, parentFolderId: folder.id });
    const start = calls.length;
    for (const op of ["people." + name + ".folderPhoto", "people." + name + ".folderImage"]) {
      for (const invalid of [{ ...args, folderId: other }, { ...args, contactId: alternate },
        { ...args, contactId: work.id }, { ...args, userId: crypto.randomUUID() }]) {
        await assert.rejects(reader.read(grant, op, invalid));
      }
      for (const id of ["people.contacts.folders", "people." + issuer, op]) {
        await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(r => r.id !== id) }, op, args));
      }
      await assert.rejects(reader.read({ ...grant, identity: { ...identity, oid: crypto.randomUUID() } }, op, args));
    }
    assert.equal(calls.length, start);
    const path = root + owner + "/contactfolders/RAWfolder%3D/contacts/RAWitem%3D/photo";
    const dimensions = { width: 648, height: 504 };
    const photo = name + ".folderPhoto", image = name + ".folderImage";
    const page = await read(photo, args, { ...dimensions, "@odata.type": "#microsoft.graph.profilePhoto",
      "@odata.mediaReadLink": "https://example.invalid/SECRET", id: "RAWphoto", other: "SECRET" });
    assert.deepEqual(page.items, [dimensions]);
    const url = new URL(calls.at(-1)!.url);
    assert.equal(url.origin + url.pathname, path);
    assert.deepEqual([...url.searchParams], [["$select", "width,height"]]);
    for (const invalid of [null, 0, -1, 1.1, 2 ** 31, "1", undefined]) {
      for (const field of ["width", "height"]) {
        await assert.rejects(read(photo, args, { ...dimensions, [field]: invalid }), { code: "provider_error" });
      }
    }
    for (const extra of [{ "@odata.type": "#microsoft.graph.contact" }, { parentFolderId: "RAWother=" },
      { "@odata.nextLink": "https://example.invalid/SECRET" }]) {
      await assert.rejects(read(photo, args, { ...dimensions, ...extra }), { code: "provider_error" });
    }
    const headers = { "Content-Type": "image/jpeg" };
    // Supply enough scan data for either SOF0 width so only the pixel bound differs.
    const wide = Uint8Array.from([...jpeg.slice(0, -3), ...Array(33).fill(0), 0xff, 0xd9]);
    const widthOffset = wide.indexOf(0xc0) + 6;
    wide.set([4, 0], widthOffset);
    const result = await read(image, args, new Response(wide, { headers }));
    assert.deepEqual(result.items, [{ mediaType: "image/jpeg", base64: Buffer.from(wide).toString("base64") }]);
    const oversized = wide.slice();
    oversized.set([4, 1], widthOffset);
    for (const response of [
      new Response(oversized, { headers }),
      new Response(jpeg, { headers: { ...headers, "Content-Range": "bytes 0-1/2" } }),
      new Response(jpeg, { headers: { "Content-Type": "image/png" } }),
      new Response(jpeg, { headers, status: 206 }),
      new Response(jpeg, { headers: { ...headers, Location: "https://example.invalid/SECRET" }, status: 302 }),
      new Response(jpeg, { headers, status: 404 }),
    ]) {
      const before = calls.length;
      await assert.rejects(read(image, args, response), { code: "provider_error" });
      assert.equal(calls.length, before + 1);
      assert.equal(calls.at(-1)?.url, path + "/$value");
      assert.equal(calls.at(-1)?.redirect, "manual");
    }
    for (const request of calls) assert.doesNotMatch(request.headers.get("prefer") ?? "", /ImmutableId/i);
  });

  for (const contacts of [true, false]) {
    const op = name + (contacts ? ".changes" : ".folderChanges");
    test(op + " correlates only within one cursor series and rejects cross-target continuations", async t => {
      const { read, pick, grant, reader, calls } = setup(t);
      const args = contacts ? { folderId: await pick("contacts.folders", {}, folder) } : {};
      const path = root + owner + "/contactFolders/" + (contacts ? "RAWfolder%3D/contacts/" : "") + "delta";
      const next = path.replace("/contactFolders/", "/contactfolders/") + "?$skiptoken=SECRET%2F1%3D";
      const delta = path + "?%24deltatoken=SECRET%2B2=";
      const row = { ...work, parentFolderId: folder.id, personalNotes: "SECRET" };
      const value = [row];
      const first = await read(op, args, { value, "@odata.nextLink": next });
      assert(first.cursor && !first.deltaCursor && !first.complete);
      const url = new URL(calls.at(-1)!.url);
      assert.equal(url.origin + url.pathname, path);
      assert.deepEqual([...url.searchParams], [["$select", "id,parentFolderId,displayName" + (contacts ? ",companyName" : "")]]);
      const marker = String(first.items[0]?.marker);
      assert.match(marker, /^change_[\w-]{43}$/);
      assert.doesNotMatch(marker, referencePattern);
      assert.equal(first.items[0]?.removed, false);
      const before = calls.length;
      for (const changes of [{ identity: { ...identity, oid: crypto.randomUUID() } }, { revision: 2 }, { lineage: "other" }]) {
        await assert.rejects(reader.read({ ...grant, ...changes }, "people." + op, args, first.cursor));
      }
      await assert.rejects(reader.read(grant, "people." + op, { ...args, limit: 2 }, first.cursor));
      await assert.rejects(reader.read(grant, "people." + op, args, next));
      assert.equal(calls.length, before);
      const last = await read(op, args, { value, "@odata.deltaLink": delta }, first.cursor);
      assert(last.deltaCursor && last.complete && !last.cursor);
      assert.equal(last.items[0]?.marker, marker);
      assert.equal(calls.at(-1)?.url, next);
      const result = await read(op, args, { value: [{ id: row.id, "@removed": { reason: "deleted" } }],
        "@odata.deltaLink": delta }, last.deltaCursor);
      assert.equal(calls.at(-1)?.url, delta);
      assert.deepEqual(result.items, [{ marker, removed: true, displayName: null,
        ...(contacts ? { companyName: null } : { parentMarker: null }) }]);
      assert.equal(pageExpiry(result), pageExpiry(first));
      for (const request of calls.slice(-3)) assert.equal(request.headers.get("prefer"), "odata.maxpagesize=10");
      const fresh = await read(op, args, { value, "@odata.deltaLink": delta });
      assert.notEqual(fresh.items[0]?.marker, marker);
      for (const link of [next, delta + "&$top=1", delta.replace("graph.microsoft.com", "other.invalid"),
        delta.replace("/" + owner + "/", owner === "me" ? "/" + me + "/" : "/me/"),
        delta.replace("/contactFolders/", "/contactFolders/../contactFolders/"),
        ...(contacts ? [delta.replace("RAWfolder", "RAWFolder")] : [])]) {
        await assert.rejects(read(op, args, { value, "@odata.deltaLink": link }), { code: "provider_error" });
      }
      for (const invalid of [{ value }, { value, "@odata.nextLink": next, "@odata.deltaLink": delta },
        { value: [{ ...row, "@removed": { reason: "deleted" } }], "@odata.deltaLink": delta },
        { value: [{ ...row, "@odata.type": "#microsoft.graph.message" }], "@odata.deltaLink": delta },
        { value: [{ ...row, parentFolderId: contacts ? "other" : row.id }], "@odata.deltaLink": delta }]) {
        await assert.rejects(read(op, args, invalid), { code: "provider_error" });
      }
      await assert.rejects(read(op, args, { value: Array(11).fill(row), "@odata.deltaLink": delta }), { code: "too_large" });
    });
  }
}
