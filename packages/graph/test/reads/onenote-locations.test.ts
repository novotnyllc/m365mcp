import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { defineRead } from "../../src/contracts.ts";
import { locationSpecs, topics } from "../../src/onenote-locations.ts";
import { groupMembership } from "../../src/reads/mail-groups.ts";
import { locationReads } from "../../src/reads/onenote-locations.ts";
import { reads } from "../../src/reads/onenote.ts";
import { reads as sites } from "../../src/reads/sharepoint.ts";
import { evidenceReads, extraReads } from "../../src/registry.ts";
import { MailReader, type GraphGrant } from "../../src/transport.ts";

const tid = "11111111-1111-4111-8111-111111111111";
const oid = "22222222-2222-4222-8222-222222222222";
const collection = "33333333-3333-4333-8333-333333333333";
const web = "44444444-4444-4444-8444-444444444444";
const group = { id: collection, displayName: "Team", "@odata.type": "#microsoft.graph.group", groupTypes: ["Unified"] };
const memberships = { value: [group, { ...group, id: web }] };
const site = { id: "example.sharepoint.com," + collection + "," + web, displayName: "Site", isPersonalSite: false,
  sharepointIds: { tenantId: tid, siteId: collection, webId: web } };
const hidden = "https://private.invalid/";
const date = "2026-07-10T14:00:00Z";
const dates = { lastModifiedDateTime: date, createdDateTime: date, links: { self: hidden }, content: hidden };
const notebook = { ...dates, id: "1-notebook", displayName: "Research", isShared: true, userRole: "Reader", isDefault: false };
const folder = { ...dates, id: "1-folder", displayName: "Reports", parentNotebook: notebook, parentSectionGroup: null };
const section = { ...folder, id: "1-section", displayName: "Current", parentSectionGroup: folder };
const page = { ...dates, id: "1-page", title: "Plan", parentNotebook: notebook, parentSection: section };

function fixture(t: TestContext) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const all = [groupMembership, ...sites, ...reads, ...locationReads];
  const records = new Map<string, string>();
  const reader = new MailReader(() => ({
    async put(_, data) { const key = crypto.randomUUID(); records.set(key, data); return key; },
    async get(_, key) { return records.get(key); },
  }), { exec(query, ...args) { return db.prepare(query).all(...args); } }, all);
  const authorities: string[] = [];
  const grant: GraphGrant = {
    identity: { tid, oid }, clientId: "client", lineage: "notes", generation: 1, revision: 1, rev: "current",
    policyVersion: "v1", rights: all.map(r => r.right), recheck() {},
    async dispatch(id, prepare) { authorities.push(id); return prepare("synthetic")(); },
  };
  const calls: URL[] = [];
  const replies: object[] = [];
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    assert.equal(request.method, "GET");
    calls.push(new URL(request.url));
    const row = replies.shift();
    assert.ok(row);
    return Response.json(row);
  });
  async function groups() {
    replies.push(memberships);
    const { items } = await reader.read(grant, groupMembership.right.id, {});
    return { groupId: items[0]?.id, other: items[1]?.id };
  }
  async function selectedSite() {
    replies.push(site, site);
    const root = (await reader.read(grant, "sharepoint.sites.root", {})).items[0]?.id;
    const id = (await reader.read(grant, "sharepoint.sites.get", { siteId: root })).items[0]?.id;
    return { siteId: id, root };
  }
  return { grant, calls, replies, groups, selectedSite, reader, authorities };
}

test("separate read choices preserve narrower owner access and reject malformed location contracts", async t => {
  const { grant, calls, replies, reader } = fixture(t);
  const own = reads.find(r => r.right.id === "onenote.notebooks");
  assert.ok(own && extraReads.includes(own));
  grant.rights = [own.right];
  replies.push({ value: [{ ...notebook, userRole: "Owner" }] });
  assert.equal((await reader.read(grant, own.right.id, {})).items[0]?.displayName, "Research");
  assert.equal(locationReads.length, 30);
  for (const contract of locationReads) {
    assert.ok(evidenceReads.includes(contract) && extraReads.includes(contract));
    assert.deepEqual(contract.right.scopes, ["Notes.Read.All"]);
    const { en, es, ja } = contract.operation.label;
    assert.ok(en && es && ja);
    await assert.rejects(reader.read(grant, contract.right.id, {}), { code: "unavailable" });
  }
  assert.equal(calls.length, 1);
  for (const spec of locationSpecs()) {
    const descriptor = { ...spec, topic: topics[spec.target], label: own.operation.label, description: "Read metadata", terms: "info" };
    for (const change of [{ scope: "Notes.ReadWrite.All" }, { target: "users" }, { path: "/me/onenote/pages" + "/content" },
      { fields: { ...spec.fields, links: "string" as const } }, { consumes: {} }, { topic: "onenote.pages" }]) {
      assert.throws(() => defineRead({ ...descriptor, ...change }));
    }
  }
});

for (const target of ["groups", "sites"] as const) {
  test(target + " reads bind each item to its verified location and project matching parent names", async t => {
    const { grant, reader, calls, replies, groups, selectedSite, authorities } = fixture(t);
    const selector = target === "groups" ? { groupId: (await groups()).groupId } : { siteId: (await selectedSite()).siteId };
    const check = target === "groups" ? memberships : site;
    const authority = target === "groups" ? groupMembership.right.id : "sharepoint.sites.get";
    const prefix = "/v1.0/" + target + "/" + (target === "groups" ? group.id : site.id) + "/onenote/";
    const op = "onenote." + target + ".";
    async function run(name: string, row: object, path: string, args = {}, single = false) {
      replies.push(check, single ? row : { value: [row] }, check);
      const result = await reader.read(grant, op + name, { ...selector, ...args });
      const url = calls.at(-2);
      assert.ok(url);
      assert.equal(decodeURIComponent(url.pathname), prefix + path);
      assert.deepEqual(authorities.slice(-3), [authority, op + name, authority]);
      assert.equal(url.searchParams.get("$top"), single ? null : "5");
      assert.doesNotMatch(url.searchParams.get("$select") ?? "", /parent|content|links/i);
      if ("parentNotebook" in row) {
        assert.equal(url.searchParams.get("$expand"), "parentNotebook(select=id,displayName,userRole,isShared)," +
          ("title" in row ? "parentSection" : "parentSectionGroup") + "(select=id,displayName)");
      } else assert.match(url.searchParams.get("$select") ?? "", /userRole/);
      assert.doesNotMatch(JSON.stringify(result), /private|1-(?:page|section|folder|notebook)|userRole|links|content/);
      const item = result.items[0];
      assert.ok(item);
      return item;
    }
    const notebookId = (await run("notebooks", notebook, "notebooks")).id;
    const sectionGroupId = (await run("sectionGroups", folder, "sectionGroups")).id;
    const sectionId = (await run("sections", section, "sections")).id;
    const pageId = (await run("pages", page, "pages")).id;
    assert.equal((await run("notebook", notebook, "notebooks/1-notebook", { notebookId }, true)).id, notebookId);
    assert.equal((await run("sectionGroup", folder, "sectionGroups/1-folder", { sectionGroupId }, true)).id, sectionGroupId);
    assert.equal((await run("section", section, "sections/1-section", { sectionId }, true)).id, sectionId);
    assert.equal((await run("page", page, "pages/1-page", { pageId }, true)).id, pageId);
    await run("notebookGroups", folder, "notebooks/1-notebook/sectionGroups", { notebookId });
    await run("notebookSections", section, "notebooks/1-notebook/sections", { notebookId });
    await run("childGroups", { ...folder, id: "1-child", parentSectionGroup: folder }, "sectionGroups/1-folder/sectionGroups", { sectionGroupId });
    await run("groupSections", section, "sectionGroups/1-folder/sections", { sectionGroupId });
    assert.deepEqual(await run("sectionPages", page, "sections/1-section/pages", { sectionId }), {
      title: "Plan", lastModifiedDateTime: date, parentNotebook: { displayName: "Research" }, parentSection: { displayName: "Current" },
    });
    replies.push(check, { value: [{ ...page, parentSection: folder }] }, check, check, { ...page, id: "1-other" }, check);
    await assert.rejects(reader.read(grant, op + "sectionPages", { ...selector, sectionId }));
    await assert.rejects(reader.read(grant, op + "page", { ...selector, pageId }));
    assert.equal(replies.length, 0);
  });
}

test("location references are account, producer and parent bound with independent grant checks", async t => {
  const { groups, selectedSite, reader, grant, calls, replies } = fixture(t);
  const { groupId, other } = await groups();
  const { siteId, root } = await selectedSite();
  replies.push(memberships, { value: [page] }, memberships);
  const pages = "onenote.groups.pages";
  const pageId = (await reader.read(grant, pages, { groupId })).items[0]?.id;
  const before = calls.length;
  for (const input of [group.id, other, siteId]) {
    await assert.rejects(reader.read(grant, "onenote.groups.page", { groupId: input, pageId }));
  }
  await assert.rejects(reader.read(grant, "onenote.sites.page", { siteId, pageId }));
  await assert.rejects(reader.read(grant, "onenote.sites.notebooks", { siteId: root }));
  await assert.rejects(reader.read(grant, "onenote.text", { pageId }));
  await assert.rejects(reader.read({ ...grant, identity: { tid, oid: web } }, pages, { groupId }));
  for (const remove of [pages, groupMembership.right.id, "onenote.groups.page"]) {
    await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(r => r.id !== remove) },
      "onenote.groups.page", { groupId, pageId }));
  }
  assert.equal(calls.length, before);
});

test("only a live group membership and nonpersonal same-tenant site survive the second check", async t => {
  const { groups, selectedSite, reader, grant, replies } = fixture(t);
  const { groupId } = await groups();
  const { siteId } = await selectedSite();
  for (const row of [{ ...group, groupTypes: [] }, { ...group, id: web }, { ...group, "@odata.type": "#microsoft.graph.user" }]) {
    replies.push({ value: [row] }, memberships, { value: [notebook] }, { value: [row] });
    for (let i = 0; i < 2; i++) await assert.rejects(reader.read(grant, "onenote.groups.notebooks", { groupId }));
    assert.equal(replies.length, 0);
  }
  for (const change of [{ isPersonalSite: true }, { isPersonalSite: null }, { deleted: {} },
    { id: site.id.replace("example", "foreign") }, { sharepointIds: { ...site.sharepointIds, tenantId: web } },
    { sharepointIds: { ...site.sharepointIds, webId: tid } }, { sharepointIds: { ...site.sharepointIds, siteId: web } }]) {
    const bad = { ...site, ...change };
    replies.push(bad, site, { value: [notebook] }, bad);
    for (let i = 0; i < 2; i++) await assert.rejects(reader.read(grant, "onenote.sites.notebooks", { siteId }));
    assert.equal(replies.length, 0);
  }
});

test("the signed-in lists return names and timestamps only, including the explicit recent notebook option", async t => {
  const { grant, reader, calls, replies } = fixture(t);
  for (const [op, row] of [["sectionGroups", folder], ["sections", section], ["pages", page]] as const) {
    replies.push({ value: [row] });
    const { items } = await reader.read(grant, "onenote.me." + op, { limit: 1 });
    assert.equal(calls.at(-1)?.pathname, "/v1.0/me/onenote/" + op);
    assert.equal(calls.at(-1)?.searchParams.get("$top"), "1");
    assert.doesNotMatch(JSON.stringify(items), /private|"id"|userRole|links|content/);
    assert.deepEqual(items[0]?.parentNotebook, { displayName: "Research" });
  }
  const recent = "onenote.me.recent";
  for (const includePersonalNotebooks of [true, false]) {
    replies.push({ value: [{ ...notebook, sourceService: "OneDriveForBusiness", webUrl: hidden }] });
    assert.deepEqual((await reader.read(grant, recent, { includePersonalNotebooks })).items, [{ displayName: "Research" }]);
    assert.equal(calls.at(-1)?.pathname, "/v1.0/me/onenote/notebooks/getRecentNotebooks(includePersonalNotebooks=" +
      includePersonalNotebooks + ")");
    assert.equal(calls.at(-1)?.searchParams.has("$select"), false);
  }
  for (const args of [{}, { includePersonalNotebooks: "true" }, { includePersonalNotebooks: false, userId: oid },
    { includePersonalNotebooks: false, limit: 11 }]) await assert.rejects(reader.read(grant, recent, args));
  assert.equal(calls.length, 5);
});

test("provider roles, timestamps, plain names, parent identifiers and result limits are checked before projection", async t => {
  const { grant, reader, replies } = fixture(t);
  for (const invalid of [
    ...["None", ["Owner"], "Unknown", undefined].map(userRole => ({ parentNotebook: { ...notebook, userRole } })),
    { parentNotebook: { ...notebook, isShared: false } }, { parentNotebook: { ...notebook, id: hidden } },
    { parentSection: { ...section, displayName: "[visit](hidden)" } }, { parentNotebook: {} },
    { lastModifiedDateTime: hidden }, { title: "a".repeat(256) }, { title: "www.example.invalid" },
    { title: hidden, displayName: "Plan" }, { title: "<img>" }, { title: "a\u202eb" }, { title: "[link](x)" }, { title: "example.invalid" }, { title: "*emphasis*" },
  ]) {
    replies.push({ value: [{ ...page, ...invalid }] });
    await assert.rejects(reader.read(grant, "onenote.me.pages", {}), { code: "provider_error" });
  }
  replies.push({ value: [page, page] });
  await assert.rejects(reader.read(grant, "onenote.me.pages", { limit: 1 }), { code: "provider_error" });
});
