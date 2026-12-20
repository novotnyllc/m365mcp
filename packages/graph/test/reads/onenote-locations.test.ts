import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { defineRead } from "../../src/contracts.ts";
import { photoBytes } from "./onenote-jpeg.ts";
import { locationMediaSpecs, locationSpecs, topics } from "../../src/onenote-locations.ts";
import { groupMembership } from "../../src/reads/mail-groups.ts";
import { locationMediaReads, locationReads } from "../../src/reads/onenote-locations.ts";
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
  const all = [groupMembership, ...sites, ...reads, ...locationReads, ...locationMediaReads];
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
    return row instanceof Response ? row : Response.json(row);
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
    const book = { displayName: "Research" };
    const container = await run("sectionGroup", folder, "sectionGroups/1-folder", { sectionGroupId }, true);
    assert.equal(container.id, sectionGroupId);
    assert.deepEqual(container.parentNotebook, book);
    assert.equal(container.parentSectionGroup, null);
    const nested = await run("sectionGroup", { ...folder, parentSectionGroup: { id: "1-parent", displayName: "Projects" } },
      "sectionGroups/1-folder", { sectionGroupId }, true);
    assert.deepEqual(nested.parentSectionGroup, { displayName: "Projects" });
    const part = await run("section", section, "sections/1-section", { sectionId }, true);
    assert.equal(part.id, sectionId);
    assert.deepEqual(part.parentNotebook, book);
    assert.deepEqual(part.parentSectionGroup, { displayName: "Reports" });
    const detail = await run("page", page, "pages/1-page", { pageId }, true);
    assert.equal(detail.id, pageId);
    assert.deepEqual(detail.parentNotebook, book);
    assert.deepEqual(detail.parentSection, { displayName: "Current" });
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

const document = (body: string) => new Response("<!DOCTYPE html><html><head><title>Private</title></head><body><div>" +
  body + "</div></body></html>", { headers: { "Content-Type": "text/html; charset=utf-8" } });
const attachment = (link: string) => '<object data="' + link + '" data-attachment="Plan.txt" type="text/plain" />';

test("location content choices are held and pin exact target, page issuer and read permission", () => {
  assert.equal(locationMediaReads.length, 4);
  for (const contract of locationMediaReads) {
    assert.ok(evidenceReads.includes(contract) && !extraReads.includes(contract));
    assert.deepEqual(contract.right.scopes, ["Notes.Read.All"]);
    const spec = locationMediaSpecs().find(s => s.op === contract.right.id);
    assert.ok(spec);
    const { en, es, ja } = contract.operation.label;
    assert.ok(en && es && ja);
    const base = { ...spec, label: contract.operation.label, topic: topics[spec.target], description: en, terms: en };
    for (const change of [
      { scope: "Notes.Read" }, { version: "beta" as const }, { op: "onenote.text" }, { target: "users" },
      { path: "/me/onenote/pages/{onenotePage-id}/content" }, { fields: { html: "string" as const } },
      { consumes: { ...spec.consumes, pageId: { kind: spec.consumes.pageId.kind, from: ["onenote.pages"], global: true as const } } },
    ]) assert.throws(() => defineRead({ ...base, ...change }));
  }
});

async function listed(t: TestContext, target: "sites" | "groups") {
  const state = fixture(t);
  const { reader, grant, calls, replies, authorities } = state;
  const groups = target === "groups" ? await state.groups() : undefined;
  const selector = groups ? { groupId: groups.groupId } : { siteId: (await state.selectedSite()).siteId };
  const check = groups ? memberships : site;
  const authority = groups ? "mail.groups.memberships" : "sharepoint.sites.get";
  const base = "https://graph.microsoft.com/v1.0/" + target + "/" + (groups ? group.id : encodeURIComponent(site.id)) + "/onenote/";
  const op = "onenote." + target + ".";
  replies.push(check, { value: [page] }, check);
  const pageId = (await reader.read(grant, op + "pages", selector)).items[0]?.id;
  assert.match(String(pageId), /^ref_/);
  calls.length = authorities.length = 0;
  const input = { ...selector, pageId };
  const text = (args = {}, actor = grant) => reader.read(actor, op + "text", { ...input, ...args });
  const resource = (args = {}, actor = grant) => reader.read(actor, op + "resource", { ...input, index: 1, image: false, ...args });
  return { ...state, check, authority, base, op, text, resource, input, other: groups?.other };
}

for (const target of ["groups", "sites"] as const) {
  test(target + " text rechecks the listing and location and returns sanitized text only", async t => {
    const { calls, replies, text, authorities, check, authority, base, op, grant } = await listed(t, target);
    grant.rights = grant.rights.filter(r => r.id !== op + "resource" && r.id !== op + "page");
    replies.push(check, page, document('<p>Hello &amp; 旅</p><a href="' + hidden + '">hidden</a><img src="' + hidden + '" />'), page, check);
    assert.deepEqual((await text()).items, [{ text: "Hello & 旅" }]);
    assert.deepEqual(authorities, [authority, op + "text", op + "text", op + "text", authority]);
    assert.equal(calls[1]?.href, calls[3]?.href);
    assert.equal(calls[1]?.searchParams.get("$select"), "id,title,lastModifiedDateTime");
    assert.equal(calls[1]?.searchParams.get("$expand"), "parentNotebook(select=id,displayName,userRole,isShared),parentSection(select=id,displayName)");
    assert.equal(calls[2]?.href, base + "pages/" + page.id + "/content");
    assert.equal(replies.length, 0);
  });

  test(target + " resources use only output IDs inside the selected location under separate authority", async t => {
    const { calls, replies, resource, text, authorities, check, authority, base, op, grant } = await listed(t, target);
    grant.rights = grant.rights.filter(r => r.id !== op + "text");
    await assert.rejects(text(), { code: "unavailable" });
    const link = base.replaceAll("%2C", ",") + "resources/0-item!1-book!456/$value";
    const image = '<img src="' + link + '" data-src-type="image/jpeg" data-fullres-src="' + link + '" data-fullres-src-type="image/jpeg" />';
    replies.push(check, page, document(image + attachment(link)), new Response("Trip notes"), page, check);
    assert.deepEqual((await resource({ index: 2 })).items, [{ mediaType: "text/plain", text: "Trip notes", base64: "" }]);
    assert.deepEqual(authorities, [authority, ...Array<string>(4).fill(op + "resource"), authority]);
    assert.equal(calls[2]?.href, base + "pages/" + page.id + "/content");
    assert.equal(calls[3]?.href, base + "resources/0-item!1-book!456/content");
    const bytes = photoBytes();
    replies.push(check, page, document(image), new Response(bytes, { headers: { "Content-Type": "image/jpeg" } }), page, check);
    assert.deepEqual((await resource({ image: true })).items, [{ mediaType: "image/jpeg", text: "", base64: Buffer.from(bytes).toString("base64") }]);
    for (const bad of [hidden, link.replace("/" + target + "/", "/users/"), link.replace(collection, tid),
      link.replace("v1.0", "beta"), link + "?q=1", link.replace("0-item", "0-item%2F"), link.replace("/$value", "/content"),
      "https://graph.microsoft.com/v1.0/me/onenote/resources/0-item/$value"]) {
      replies.push(check, page, document(attachment(bad)));
      const before = calls.length;
      await assert.rejects(resource());
      assert.equal(calls.length, before + 3);
    }
  });

  test(target + " content requires an unchanged receipt from the same page list and issuer", async t => {
    const { replies, text, resource, calls, check, grant, op, authority, input, other, reader } = await listed(t, target);
    for (const right of [op + "pages", authority, op + "text"]) {
      await assert.rejects(text({}, { ...grant, rights: grant.rights.filter(r => r.id !== right) }));
    }
    if (other) await assert.rejects(text({ groupId: other }));
    await assert.rejects(text({ pageId: page.id }));
    await assert.rejects(text({ url: hidden }));
    await assert.rejects(resource({ index: 11 }));
    await assert.rejects(reader.read(grant, "onenote.sharedText", { pageId: input.pageId }));
    assert.equal(calls.length, 0);
    for (const changed of [
      { id: "1-other" }, { title: "Different" }, { lastModifiedDateTime: "2026-08-01T01:00:00Z" },
      { parentSection: { ...section, id: "1-other" } }, { parentNotebook: { ...notebook, userRole: "Contributor" } },
      { parentNotebook: { ...notebook, id: "1-other" } }, { parentNotebook: { ...notebook, isShared: false } },
      { parentSection: undefined }, { "@removed": {} },
    ]) {
      const bad = { ...page, ...changed };
      replies.push(check, bad, check, page, document("safe"), bad);
      await assert.rejects(text());
      await assert.rejects(text());
      assert.equal(replies.length, 0);
    }
    replies.push(check, page, document("safe"), page, target === "groups" ? { value: [] } : { ...site, isPersonalSite: true });
    await assert.rejects(text());
    assert.equal(replies.length, 0);
  });
}

test("location content obeys exact media, markup, redirect and byte restrictions", async t => {
  const { replies, text, resource, check, base } = await listed(t, "groups");
  for (const response of [document("a".repeat(4097)), document("a".repeat(65536)), document(hidden), document("<p hidden>bad</p>"),
    new Response("text"), new Response(null, { status: 302, headers: { location: hidden } }),
    new Response(Uint8Array.of(255), { headers: { "Content-Type": "text/html" } })]) {
    replies.push(check, page, response);
    await assert.rejects(text());
    assert.equal(replies.length, 0);
  }
  for (const value of ["[link](path)", "www.example.invalid", "example.invalid", "**markup**"]) {
    replies.push(check, page, document(value), ...(value.startsWith("www.") ? [] : [page]));
    await assert.rejects(text());
    assert.equal(replies.length, 0);
  }
  for (const response of [new Response("x".repeat(4097)), new Response("binary", { headers: { "Content-Type": "image/jpeg" } }),
    new Response(null, { status: 302, headers: { location: hidden } })]) {
    replies.push(check, page, document(attachment(base + "resources/0-file/$value")), response);
    await assert.rejects(resource());
    assert.equal(replies.length, 0);
  }
});

test("a page listed under a metadata-only grant cannot be upgraded to a content receipt", async t => {
  const { grant, calls, replies, groups, reader } = fixture(t);
  const { groupId } = await groups();
  const original = grant.rights.filter(r => !locationMediaReads.some(read => read.right.id === r.id));
  replies.push(memberships, { value: [page] }, memberships);
  const pageId = (await reader.read({ ...grant, rights: original }, "onenote.groups.pages", { groupId })).items[0]?.id;
  const before = calls.length;
  await assert.rejects(reader.read({ ...grant, rights: original }, "onenote.groups.text", { groupId, pageId }), { code: "unavailable" });
  assert.equal(calls.length, before);
  replies.push(memberships);
  await assert.rejects(reader.read(grant, "onenote.groups.text", { groupId, pageId }));
  assert.equal(calls.length, before + 1);
});
