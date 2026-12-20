import { groupMembership } from "../../src/reads/mail-groups.ts";
import { heldVocabularies } from "../../src/reads/site-vocabulary.ts";
import { vocabularySpecs } from "../../src/site-vocabulary.ts";
import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { defineRead } from "../../src/contracts.ts";
import { generalTermReads } from "../../src/reads/general-terms.ts";
import { generalTermSpecs } from "../../src/general-terms.ts";
import { placementSpecs } from "../../src/site-placement.ts";
import { validateConsumers } from "../../src/references.ts";
import { siteNavigationSpecs } from "../../src/site-navigation.ts";
import { heldPagePlacements, heldSiteNavigation } from "../../src/reads/site-navigation.ts";
import { heldBranchReads, pendingSiteReads, reads as currentReads } from "../../src/reads/sharepoint.ts";
import { MailReader, type GraphGrant } from "../../src/transport.ts";

const reads = [groupMembership, ...heldVocabularies, ...heldPagePlacements, ...heldSiteNavigation, ...currentReads, ...pendingSiteReads, ...heldBranchReads, ...generalTermReads];

const tid = "aaaa1111-0000-0000-0000-000000000001";
const collection = "aaaa1111-0000-0000-0000-000000000002";
const web = "aaaa1111-0000-0000-0000-000000000003";
const other = "aaaa1111-0000-0000-0000-000000000004";
const site = {
  id: "example.sharepoint.com," + collection + "," + web, displayName: "Project",
  sharepointIds: { tenantId: tid, siteId: collection, webId: web, siteUrl: "PRIVATE" },
};
const list = { id: "bbbb1111-0000-0000-0000-000000000005", name: "Files",
  list: { template: "documentLibrary", extra: "PRIVATE" } };
const root = "v1.0/sites/" + encodeURIComponent(site.id);
const listPath = root + "/lists/" + list.id;
const siteSelect = "id,displayName,name,lastModifiedDateTime,sharepointIds";
const listSelect = "id,name,displayName,list,lastModifiedDateTime";
const itemSelect = "id,createdDateTime,lastModifiedDateTime,contentType";
const pageSelect = "id,title,pageLayout,lastModifiedDateTime";
const time = "2026-01-01T00:00:00Z";

function fixture(t: TestContext) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const records = new Map<string, string>();
  const reader = new MailReader(() => ({
    async get(_, key) { return records.get(key); },
    async put(_, value, _expiresAt, check) {
      check();
      const key = String(records.size).padStart(24, "0");
      records.set(key, value);
      return key;
    },
  }), { exec(query, ...params) { return db.prepare(query).all(...params); } }, reads);
  const grant: GraphGrant = {
    identity: { tid, oid: "subject" }, clientId: "client", lineage: "line", generation: 1, revision: 1,
    rev: "revision", policyVersion: "policy", rights: reads.map(read => read.right), recheck() {},
    dispatch(_, prepare) { return prepare("synthetic")(); },
  };
  const calls: Request[] = [];
  let response: unknown;
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    calls.push(request);
    return Response.json(typeof response === "function" ? response() : response);
  });
  async function read(op: string, args: object, path: string, select: string, row: object, single = false) {
    const value = {
      ...row, "@odata.id": "PRIVATE", webUrl: "PRIVATE", newsWebUrl: "PRIVATE", bannerImageWebUrl: "PRIVATE",
      canvasLayout: { webParts: ["PRIVATE"] }, titleArea: "PRIVATE", body: "PRIVATE", createdBy: "PRIVATE",
      fields: { Title: "PRIVATE" }, content: "PRIVATE", comment: "PRIVATE", defaultValue: "PRIVATE", items: ["PRIVATE"],
    };
    response = single ? value : { value: [value] };
    const before = calls.length;
    const result = await reader.read(grant, "sharepoint." + op, args);
    assert.equal(calls.length, before + 1);
    assert.equal(calls[before]?.method, "GET");
    const expected = new URL("https://graph.microsoft.com/" + path);
    if (select) {
      expected.searchParams.set("$select", select);
      if (!single) expected.searchParams.set("$top", "5");
      if (op === "taxonomy.set") expected.searchParams.set("$expand", "parentGroup");
    }
    assert.equal(calls[before]?.url, expected.href);
    assert.doesNotMatch(JSON.stringify(result), /PRIVATE|sharepoint\.com|tenantId/);
    const item = result.items[0];
    assert(item);
    if ("id" in item) assert.match(String(item.id), /^ref_/);
    return item;
  }
  async function denied(op: string, args: object, access = grant) {
    const before = calls.length;
    await assert.rejects(reader.read(access, "sharepoint." + op, args), error =>
      error instanceof Error && "code" in error && ["invalid_arguments", "unavailable"].includes(String(error.code)));
    assert.equal(calls.length, before);
  }
  const followed = async () => ({ siteId: (await read("sites.followed", {}, "v1.0/me/followedSites", siteSelect, site)).id });
  const library = async (args: object) => ({ ...args, listId: (await read("lists.list", args, root + "/lists", listSelect, list)).id });
  const selectedSite = async () => ({ siteId: (await read("sites.get", await followed(), root,
    "id,displayName,name,lastModifiedDateTime,createdDateTime,isPersonalSite,sharepointIds", site, true)).id });
  return { calls, reader, grant, read, denied, followed, library, selectedSite, respond(value: unknown) { response = value; } };
}

test("followed sites require a matching tenant, site collection and web before issuing a reference", async t => {
  const { reader, grant, respond, denied, followed } = fixture(t);
  for (const row of [
    { id: site.id }, { ...site, sharepointIds: { siteId: collection, webId: web } },
    ...[{ tenantId: other }, { siteId: other }, { webId: other }].map(change =>
      ({ ...site, sharepointIds: { ...site.sharepointIds, ...change } })),
    ...["root", "https://" + site.id, site.id.replace(".com", ".com.invalid"), site.id + "/lists",
      site.id.replaceAll(",", "%2C")].map(id => ({ ...site, id })),
  ]) {
    respond({ value: [row] });
    await assert.rejects(reader.read(grant, "sharepoint.sites.followed", {}), { code: "provider_error" });
  }
  const args = await followed();
  for (const invalid of [{ siteId: site.id }, { ...args, tenantId: tid }, { ...args, path: "root" }, { ...args, version: "beta" }]) {
    await denied("sites.get", invalid);
  }
  await denied("sites.get", args, { ...grant, identity: { ...grant.identity, tid: other } });
  for (const removed of ["sharepoint.sites.followed", "sharepoint.sites.get"]) {
    await denied("sites.get", args, { ...grant, rights: grant.rights.filter(right => right.id !== removed) });
  }
  respond({ ...site, id: site.id.replace(web, other), sharepointIds: { ...site.sharepointIds, webId: other } });
  await assert.rejects(reader.read(grant, "sharepoint.sites.get", args), { code: "provider_error" });
});

test("a child must be rechecked as a site and keeps its parent grant history", async t => {
  const { read, denied, grant } = fixture(t);
  const siteId = (await read("sites.root", {}, "v1.0/sites/root", siteSelect, site, true)).id;
  const child = { ...site, id: site.id.replace(web, other), sharepointIds: { ...site.sharepointIds, webId: other } };
  const ref = (await read("sites.children", { siteId }, root + "/sites", siteSelect, child)).id;
  await denied("lists.list", { siteId: ref });
  const selected = await read("sites.get", { siteId: ref }, root.replace(web, other),
    "id,displayName,name,lastModifiedDateTime,createdDateTime,isPersonalSite,sharepointIds", child, true);
  const args = { siteId: selected.id };
  await read("sites.locale", args, "beta/sites/" + encodeURIComponent(child.id) + "/settings",
    "languageTag,timeZone", { languageTag: "ja-JP", timeZone: "+09:00" }, true);
  await denied("sites.locale", args, { ...grant, rights: grant.rights.filter(right => right.id !== "sharepoint.sites.root") });
});

test("libraries, list items and version records stay bound to every parent", async t => {
  const { reader, grant, read, denied, followed, library, respond } = fixture(t);
  const parent = await followed();
  const args = await library(parent);
  const detail = await read("lists.get", args, listPath, listSelect + ",createdDateTime", list, true);
  assert.deepEqual(detail.list, { template: "documentLibrary" });
  const row = { id: "7", createdDateTime: time, contentType: { name: "Document", id: "PRIVATE" } };
  const items = listPath + "/items";
  const item = await read("items.list", args, items, "", row);
  assert.deepEqual(item.contentType, { name: "Document" });
  await denied("items.list", { ...args, limit: 5 });
  respond({ value: Array(11).fill(row) });
  await assert.rejects(reader.read(grant, "sharepoint.items.list", args), { code: "too_large" });
  const chosen = { ...args, itemId: item.id };
  assert.equal((await read("items.get", chosen, items + "/7", itemSelect, row, true)).id, item.id);
  const path = items + "/7/versions";
  const version = { id: "3.0", lastModifiedDateTime: time };
  const versionId = (await read("versions.list", chosen, path, "id,lastModifiedDateTime", version)).id;
  await read("versions.get", { ...chosen, versionId }, path + "/3.0", "id,lastModifiedDateTime", version, true);
  const snapshots = items + "/7/documentSetVersions";
  const set = { id: "1", createdDateTime: time, shouldCaptureMinorVersion: true };
  const select = "id,createdDateTime,shouldCaptureMinorVersion";
  const setVersionId = (await read("versions.sets", chosen, snapshots, select, set)).id;
  await read("versions.set", { ...chosen, setVersionId }, snapshots + "/1", select + ",lastModifiedDateTime", set, true);
  const anotherItem = await read("items.list", args, items, "", { ...row, id: "8" });
  const anotherList = await read("lists.list", parent, root + "/lists", listSelect, { ...list, id: other });
  await denied("versions.get", { ...chosen, versionId: setVersionId });
  await denied("versions.get", { ...chosen, versionId, itemId: anotherItem.id });
  await denied("items.get", { ...chosen, listId: anotherList.id });
  await denied("items.get", { ...chosen, itemId: "7" });
  await denied("items.get", { ...chosen, fields: ["Title"] });
  respond({ value: [{ ...version, id: "../versions" }] });
  await assert.rejects(reader.read(grant, "sharepoint.versions.list", chosen), { code: "provider_error" });
});

test("page casts accept references only from their own collection and verify the raw result ID", async t => {
  const { reader, grant, read, denied, followed, respond } = fixture(t);
  const args = await followed();
  const page = { id: other, title: "News", pageLayout: "article" };
  const pages = root + "/pages";
  const pageId = (await read("pages.list", args, pages, pageSelect, page)).id;
  await read("pages.get", { ...args, pageId }, pages + "/" + other, pageSelect + ",createdDateTime", page, true);
  const articleSelect = pageSelect + ",promotionKind,showComments";
  const articles = pages + "/microsoft.graph.sitePage";
  const article = await read("pages.articles", args, articles, articleSelect, page);
  const chosen = { ...args, pageId: article.id };
  await read("pages.article", chosen, pages + "/" + other + "/microsoft.graph.sitePage",
    "title,pageLayout,lastModifiedDateTime,promotionKind,showComments,showRecommendedPages,id", page, true);
  await denied("pages.article", { ...args, pageId });
  respond({ ...page, id: web });
  await assert.rejects(reader.read(grant, "sharepoint.pages.article", chosen), { code: "provider_error" });
  const beta = root.replace("v1.0/", "beta/");
  const links = beta + "/pages";
  const news = await read("pages.newsLinks", args, links + "/microsoft.graph.newsLinkPage", pageSelect, page);
  await read("pages.newsLink", { ...args, pageId: news.id }, links + "/" + other + "/microsoft.graph.newsLinkPage",
    "title,pageLayout,lastModifiedDateTime,createdDateTime,id", page, true);
  await denied("pages.newsLink", chosen);
  const templates = beta + "/pageTemplates";
  const template = await read("pages.templates", args, templates + "/microsoft.graph.pageTemplate", pageSelect, page);
  await read("pages.template", { ...args, templateId: template.id }, templates + "/" + other + "/microsoft.graph.pageTemplate",
    "title,pageLayout,lastModifiedDateTime,createdDateTime,id", page, true);
});

test("site, list and content type field definitions cannot substitute even when raw IDs match", async t => {
  const { read, denied, followed, library } = fixture(t);
  const parent = await followed();
  const args = await library(parent);
  const field = { id: other, name: "Status", required: true };
  const type = { id: "0x01", name: "Item", sealed: true };
  const fieldSelect = "id,name,displayName,required,readOnly";
  const typeSelect = "id,name,readOnly,sealed";
  const columns = async (level: string, target: object, path: string) => {
    const ref = await read("columns." + level, target, path + "/columns", fieldSelect, field);
    const args = { ...target, columnId: ref.id };
    const detail = path + "/columns/" + other;
    const typed = level.endsWith("Type");
    const select = fieldSelect + ",indexed,enforceUniqueValues,choice,text" + (typed ? ",term" : "");
    const choice = { choices: ["Draft", "Ready"], allowTextEntry: false, displayAs: "dropDownMenu" };
    const result = await read("columns." + level + "Column", args, detail, select,
      { ...field, choice: { ...choice, defaultValue: "PRIVATE" } }, true);
    assert.equal(result.required, true);
    assert.deepEqual(result.choice, choice);
    const text = { maxLength: 80, allowMultipleLines: false, appendChangesToExistingText: false };
    const plain = await read("columns." + level + "Column", args, detail, select,
      { ...field, text: { ...text, validation: "PRIVATE" } }, true);
    assert.deepEqual(plain.text, text);
    const term = { allowMultipleValues: true, showFullyQualifiedName: false };
    const tags = await read("columns." + level + "Column", args, detail, select,
      { ...field, term: { ...term, parentTerm: "PRIVATE", termSet: { id: "PRIVATE" } } }, true);
    assert.deepEqual(tags.term, typed ? term : undefined);
    return ref.id;
  };
  const siteColumn = await columns("site", parent, root);
  await columns("list", args, listPath);
  await denied("columns.listColumn", { ...args, columnId: siteColumn });
  for (const [level, target, path] of [["site", parent, root], ["list", args, listPath]] as const) {
    const types = path + "/contentTypes";
    const typeId = (await read("types." + level, target, types, typeSelect, type)).id;
    const selected = { ...target, typeId };
    await read("types." + level + "Type", selected, types + "/0x01", typeSelect, type, true);
    await columns(level + "Type", selected, types + "/0x01");
    if (level === "site") await denied("types.listType", { ...args, typeId });
  }
});

test("page layout gives section settings and column widths without page bodies", async t => {
  const { followed, read, denied } = fixture(t);
  const parent = await followed();
  const page = await read("pages.articles", parent, root + "/pages/microsoft.graph.sitePage",
    pageSelect + ",promotionKind,showComments", { id: other, title: "Layout" });
  const args = { ...parent, pageId: page.id };
  const canvas = root + "/pages/" + other + "/microsoft.graph.sitePage/canvasLayout";
  const path = canvas + "/horizontalSections";
  const row = { id: "1", layout: "twoColumns", emphasis: "soft", columns: ["PRIVATE"] };
  const select = "id,layout,emphasis";
  const section = await read("pages.sections", args, path, select, row);
  const selected = { ...args, sectionId: section.id };
  await read("pages.section", selected, path + "/1", select, row, true);
  const column = { id: "1", width: 6, webparts: [{ innerHtml: "PRIVATE" }] };
  const columns = path + "/1/columns";
  const ref = await read("pages.columns", selected, columns, "id,width", column);
  assert.equal(ref.width, 6);
  await read("pages.column", { ...selected, columnId: ref.id }, columns + "/1", "id,width", column, true);
  await denied("pages.column", { ...selected, columnId: section.id });
  await read("pages.verticalSection", args, canvas + "/verticalSection", "emphasis",
    { emphasis: "neutral", webparts: ["PRIVATE"] }, true);
});

test("operation progress excludes results, URLs, operation IDs and error data", async t => {
  const { read, followed, library } = fixture(t);
  const parent = await followed();
  const args = await library(parent);
  const row = { type: "contentTypeCopy", status: "running", percentageComplete: 40, id: "PRIVATE",
    resourceLocation: "PRIVATE", statusDetail: "PRIVATE", resourceId: "PRIVATE" };
  const select = "status,type,percentageComplete,createdDateTime,lastActionDateTime";
  const item = await read("sites.progress", parent, root + "/operations", select, row);
  assert.deepEqual(item, { type: "contentTypeCopy", status: "running", percentageComplete: 40 });
  await read("lists.progress", args, listPath + "/operations", select, row);
});

test("taxonomy is site-bound and separately authorized, with localized names only", async t => {
  const { followed, read, grant, denied } = fixture(t);
  const parent = await followed();
  const path = root + "/termStore";
  const languages = { defaultLanguageTag: "en-US", languageTags: ["en-US", "es-ES"] };
  await read("taxonomy.languages", parent, path, "defaultLanguageTag,languageTags", languages, true);
  const group = { id: other, displayName: "Topics", scope: "global", parentSiteId: "PRIVATE" };
  const groups = path + "/groups";
  const ref = await read("taxonomy.groups", parent, groups, "id,displayName,scope", group);
  const args = { ...parent, groupId: ref.id };
  await read("taxonomy.group", args, groups + "/" + other, "id,displayName,scope,createdDateTime", group, true);
  const label = { languageTag: "es-ES", name: "Transporte" };
  const row = await read("taxonomy.sets", args, groups + "/" + other + "/sets", "id,localizedNames",
    { id: collection, localizedNames: [{ ...label, extra: "PRIVATE" }], properties: ["PRIVATE"] });
  assert.deepEqual(row.localizedNames, [label]);
  await denied("taxonomy.sets", { ...args, groupId: row.id });
  await denied("taxonomy.groups", parent, { ...grant, rights: grant.rights.filter(r => !r.scopes.includes("TermStore.Read.All")) });
  await denied("taxonomy.groups", {}, grant);
});

test("a term set requires its original group before exposing child labels or reuse types", async t => {
  const { followed, read, denied, reader, grant, respond } = fixture(t);
  const parent = await followed();
  const store = root + "/termStore";
  const groups = store + "/groups";
  const group = { id: other, displayName: "Topics" };
  const groupId = (await read("taxonomy.groups", parent, groups, "id,displayName,scope", group)).id;
  const another = (await read("taxonomy.groups", parent, groups, "id,displayName,scope", { ...group, id: web })).id;
  const names = [{ languageTag: "en-US", name: "Transport" }];
  const row = { id: collection, localizedNames: names };
  const found = await read("taxonomy.sets", { ...parent, groupId }, groups + "/" + other + "/sets", "id,localizedNames", row);
  const check = { ...parent, groupId, setId: found.id };
  await denied("taxonomy.set", { ...check, groupId: another });
  await denied("taxonomy.terms", { ...parent, setId: found.id });
  for (const invalid of [row, { ...row, parentGroup: { id: web } }]) {
    respond(invalid);
    await assert.rejects(reader.read(grant, "sharepoint.taxonomy.set", check), { code: "provider_error" });
  }
  const set = store + "/sets/" + collection;
  const verified = await read("taxonomy.set", check, set, "id,localizedNames,createdDateTime",
    { ...row, parentGroup: { id: other, description: "PRIVATE" } }, true);
  const args = { ...parent, setId: verified.id };
  const label = { languageTag: "en-US", name: "Bus", isDefault: true };
  const term = { id: web, labels: [{ ...label, extra: "PRIVATE" }], descriptions: ["PRIVATE"] };
  const first = await read("taxonomy.terms", args, set + "/children", "id,labels,lastModifiedDateTime", term);
  assert.deepEqual(first.labels, [label]);
  const selected = { ...args, termId: first.id };
  const path = set + "/terms/" + web;
  await read("taxonomy.term", selected, path, "id,labels,lastModifiedDateTime,createdDateTime", term, true);
  const grouped = { ...check, termId: first.id };
  const inGroup = await read("taxonomy.groupTerm", grouped, groups + "/" + other + "/sets/" + collection + "/terms/" + web,
    "id,labels,lastModifiedDateTime,createdDateTime", term, true);
  assert.deepEqual(inGroup, { id: first.id, labels: [label] });
  const wrongSet = await read("taxonomy.sets", { ...parent, groupId }, groups + "/" + other + "/sets",
    "id,localizedNames", { ...row, id: web });
  for (const override of [{ groupId: another }, { setId: verified.id }, { setId: wrongSet.id }, { termId: web }]) {
    await denied("taxonomy.groupTerm", { ...grouped, ...override });
  }
  for (const missing of ["groupTerm", "groups", "sets", "set", "terms"]) {
    await denied("taxonomy.groupTerm", grouped, { ...grant,
      rights: grant.rights.filter(right => right.id !== "sharepoint.taxonomy." + missing) });
  }
  respond({ ...term, id: collection });
  await assert.rejects(reader.read(grant, "sharepoint.taxonomy.groupTerm", grouped), { code: "provider_error" });
  const child = await read("taxonomy.children", selected, path + "/children", "labels,lastModifiedDateTime",
    { ...term, id: other });
  assert.deepEqual(child, { labels: [label] });
  const branchSelect = "id,labels,lastModifiedDateTime";
  const branch = await read("taxonomy.branch", selected, path + "/children", branchSelect, { ...term, id: other });
  const nested = { ...args, termId: branch.id };
  const nestedPath = set + "/terms/" + other;
  await denied("taxonomy.descendant", selected);
  await denied("taxonomy.branchRelations", selected);
  await denied("taxonomy.term", nested);
  await denied("taxonomy.children", nested);
  await denied("taxonomy.descendant", { ...nested, setId: found.id });
  const deep = await read("taxonomy.branch", nested, nestedPath + "/children", branchSelect, { ...term, id: tid });
  const chosen = { ...args, termId: deep.id };
  const deeperPath = set + "/terms/" + tid;
  const result = await read("taxonomy.descendant", chosen, deeperPath, branchSelect + ",createdDateTime", { ...term, id: tid }, true);
  assert.equal(result.id, deep.id);
  const flags = await read("taxonomy.branchRelations", chosen, deeperPath + "/relations", "relationship",
    { relationship: "pin", fromTerm: "PRIVATE", toTerm: "PRIVATE" });
  assert.deepEqual(flags, { relationship: "pin" });
  for (const key of ["groups", "sets", "set", "terms", "branch"]) {
    await denied("taxonomy.descendant", chosen, { ...grant,
      rights: grant.rights.filter(r => r.id !== "sharepoint.taxonomy." + key) });
  }
  respond({ value: [{ ...term, id: tid }] });
  await assert.rejects(reader.read(grant, "sharepoint.taxonomy.branch", chosen), { code: "provider_error" });
  respond({ ...term, id: web });
  await assert.rejects(reader.read(grant, "sharepoint.taxonomy.descendant", chosen), { code: "provider_error" });
  respond({ value: [{ relationship: "unknown" }] });
  await assert.rejects(reader.read(grant, "sharepoint.taxonomy.branchRelations", chosen), { code: "provider_error" });
  const relation = { relationship: "pin", fromTerm: "PRIVATE", toTerm: "PRIVATE" };
  await read("taxonomy.relations", args, set + "/relations", "relationship", relation);
  await read("taxonomy.termRelations", selected, path + "/relations", "relationship", relation);
  await denied("taxonomy.term", selected, { ...grant,
    rights: grant.rights.filter(right => right.id !== "sharepoint.taxonomy.groups") });
});

test("keyword results need a tenant check and a separate site lookup before opening lists", async t => {
  const { reader, grant, calls, respond, denied, read, library } = fixture(t);
  for (const args of [{}, { query: "*" }, { query: "News OR Sites" }, { query: "News", filter: "all" }]) {
    await denied("sites.search", args);
  }
  const query = "Project 東京";
  respond({ value: [{ ...site, sharepointIds: { ...site.sharepointIds, tenantId: other } }] });
  await assert.rejects(reader.read(grant, "sharepoint.sites.search", { query }), { code: "provider_error" });
  respond({ value: [{ ...site, webUrl: "PRIVATE", description: "PRIVATE" }] });
  const result = await reader.read(grant, "sharepoint.sites.search", { query, limit: 3 });
  const expected = new URL("https://graph.microsoft.com/v1.0/sites");
  expected.search = new URLSearchParams({ search: query, $select: siteSelect, $top: "3" }).toString().replaceAll("+", "%20");
  assert.equal(calls.at(-1)?.url, expected.href);
  assert.doesNotMatch(JSON.stringify(result), /PRIVATE|sharepoint\.com|tenantId/);
  const siteId = result.items[0]?.id;
  assert.match(String(siteId), /^ref_/);
  await denied("lists.list", { siteId });
  const checked = await read("sites.get", { siteId }, root,
    "id,displayName,name,lastModifiedDateTime,createdDateTime,isPersonalSite,sharepointIds", site, true);
  await library({ siteId: checked.id });
  await denied("lists.list", { siteId: checked.id }, {
    ...grant, rights: grant.rights.filter(right => right.id !== "sharepoint.sites.search"),
  });
});

test("Title has its own read grant, exact expansion and matching list item", async t => {
  const { reader, grant, calls, respond, denied, read, followed, library } = fixture(t);
  const parent = await library(await followed());
  const row = { id: "7", fields: { Title: "Roadmap", Notes: "PRIVATE" }, attachments: ["PRIVATE"] };
  const item = await read("items.list", parent, listPath + "/items", "", row);
  const args = { ...parent, itemId: item.id };
  await denied("items.title", args, { ...grant, rights: grant.rights.filter(right => right.id !== "sharepoint.items.title") });
  await denied("items.title", { ...args, field: "Notes" });
  respond(row);
  const result = await reader.read(grant, "sharepoint.items.title", args);
  const expected = new URL("https://graph.microsoft.com/" + listPath + "/items/7");
  expected.search = new URLSearchParams({ $select: "id", $expand: "fields(select=Title)" }).toString();
  assert.equal(calls.at(-1)?.url, expected.href);
  assert.deepEqual(result.items[0]?.fields, { Title: "Roadmap" });
  assert.doesNotMatch(JSON.stringify(result), /PRIVATE|sharepoint\.com/);
  respond({ ...row, id: "8" });
  await assert.rejects(reader.read(grant, "sharepoint.items.title", args), { code: "provider_error" });
});

test("web part titles and positions preserve page order and do not expose HTML or settings", async t => {
  const { followed, read, denied, reader, grant, respond } = fixture(t);
  const parent = await followed();
  const article = await read("pages.articles", parent, root + "/pages/microsoft.graph.sitePage",
    pageSelect + ",promotionKind,showComments", { id: other, title: "Overview" });
  const page = { ...parent, pageId: article.id };
  const path = root + "/pages/" + other + "/microsoft.graph.sitePage";
  const data = { title: "Image", dataVersion: "1.9" };
  const image = { id: web, webPartType: "PRIVATE", data: { ...data, properties: { image: "PRIVATE" },
    serverProcessedContent: { links: ["PRIVATE"] }, audiences: ["PRIVATE"], description: "PRIVATE" } };
  const text = { id: collection, innerHtml: "<p>PRIVATE</p>" };
  respond({ value: [text, image] });
  const parts = await reader.read(grant, "sharepoint.pages.parts", page);
  assert.deepEqual(parts.items.map(part => part.data), [undefined, data]);
  assert.doesNotMatch(JSON.stringify(parts), /PRIVATE|innerHtml|sharepoint\.com/);
  assert.match(String(parts.items[0]?.id), /^ref_/);
  const row = await read("pages.parts", page, path + "/webparts", "", image);
  const selected = { ...page, partId: row.id };
  const detail = path + "/webParts/" + web;
  const result = await read("pages.part", selected, detail, "", image, true);
  assert.deepEqual(result, { id: row.id, data });
  const placement = { columnId: 1, horizontalSectionId: 2, isInVerticalSection: false };
  assert.deepEqual(await read("pages.position", selected, detail + "/getPositionOfWebPart", "",
    { ...placement, webpartIndex: "PRIVATE" }, true), placement);
  const canvas = path + "/canvasLayout";
  const vertical = await read("pages.verticalParts", page, canvas + "/verticalSection/webparts", "", text);
  assert.deepEqual(Object.keys(vertical), ["id"]);
  const sections = canvas + "/horizontalSections";
  const section = await read("pages.sections", page, sections, "id,layout,emphasis", { id: "1", layout: "oneColumn" });
  const one = { ...page, sectionId: section.id };
  const column = await read("pages.columns", one, sections + "/1/columns", "id,width", { id: "1", width: 12 });
  const cell = await read("pages.columnParts", { ...one, columnId: column.id }, sections + "/1/columns/1/webparts", "", image);
  assert.deepEqual(cell.data, data);
  for (const partId of [cell.id, vertical.id, article.id, web, "1"]) {
    await denied("pages.position", { ...page, partId });
  }
  const standardPart = { ...image, "@odata.type": "#microsoft.graph.standardWebPart" };
  const textPart = { ...text, "@odata.type": "#microsoft.graph.textWebPart" };
  respond({ value: standardPart });
  assert.deepEqual((await reader.read(grant, "sharepoint.pages.part", selected)).items, [result]);
  respond({ value: textPart });
  assert.deepEqual((await reader.read(grant, "sharepoint.pages.part", { ...page, partId: parts.items[0]?.id })).items,
    [{ id: parts.items[0]?.id }]);
  for (const invalid of [text, { value: textPart }, { value: [standardPart] }, { value: image },
    { value: { ...standardPart, value: textPart } }, { id: web, value: standardPart },
    { value: { ...standardPart, "@odata.type": "#microsoft.graph.sitePage" } }]) {
    respond(invalid);
    await assert.rejects(reader.read(grant, "sharepoint.pages.part", selected), { code: "provider_error" });
  }
  respond({ value: { ...standardPart, ...placement } });
  await assert.rejects(reader.read(grant, "sharepoint.pages.position", selected), { code: "provider_error" });
});

test("library details require an exact local site, list and item and cannot expose download links", async t => {
  const { grant, reader, respond, followed, library, read, denied } = fixture(t);
  const parent = await library(await followed());
  const selected = await read("items.list", parent, listPath + "/items", "", { id: "7" });
  const args = { ...parent, itemId: selected.id };
  const ids = { ...site.sharepointIds, listId: list.id, listItemId: "7" };
  const details = { name: "Plan.docx", size: 123, createdDateTime: time, lastModifiedDateTime: time };
  const row = { ...details, sharepointIds: ids, id: "PRIVATE", "@microsoft.graph.downloadUrl": "PRIVATE",
    parentReference: { driveId: "PRIVATE" }, file: { hashes: "PRIVATE" }, permissions: ["PRIVATE"] };
  const result = await read("items.file", args, listPath + "/items/7/driveItem",
    "name,size,createdDateTime,lastModifiedDateTime,sharepointIds,remoteItem,deleted", row, true);
  assert.deepEqual(result, details);
  await denied("items.file", { ...args, itemId: "7" });
  await denied("items.file", { ...args, driveId: "extra" });
  await denied("items.file", args, { ...grant, rights: grant.rights.filter(r => r.id !== "sharepoint.items.list") });
  for (const change of [
    { remoteItem: {} }, { deleted: {} }, { sharepointIds: undefined },
    ...["tenantId", "siteId", "webId", "listId", "listItemId"].flatMap(key =>
      [undefined, key === "listItemId" ? "8" : other].map(value => ({ sharepointIds: { ...ids, [key]: value } }))),
  ]) {
    respond({ ...row, ...change });
    await assert.rejects(reader.read(grant, "sharepoint.items.file", args), { code: "provider_error" });
  }
});

test("site access counts preserve gaps and list activity excludes actors, actions and linked items", async t => {
  const { followed, library, read, denied } = fixture(t);
  const parent = await followed();
  const access = { actionCount: 18, actorCount: 4 };
  const incompleteData = { missingDataBeforeDateTime: time, wasThrottled: true };
  for (const [op, route] of [["views", "allTime"], ["weekViews", "lastSevenDays"]]) {
    const stats = await read("sites." + op, parent, root + "/analytics/" + route, "access,incompleteData",
      { access: { ...access, actor: "PRIVATE" }, incompleteData, activities: ["PRIVATE"] }, true);
    assert.deepEqual(stats, { access, incompleteData });
  }
  const args = await library(parent);
  const item = await read("items.list", args, listPath + "/items", "", { id: "7" });
  const row = { activityDateTime: time, actor: "PRIVATE", driveItem: "PRIVATE", action: { edit: "PRIVATE" } };
  assert.deepEqual(await read("lists.activity", args, listPath + "/activities", "", row), { activityDateTime: time });
  const chosen = { ...args, itemId: item.id };
  assert.deepEqual(await read("items.activity", chosen, listPath + "/items/7/activities", "", row), { activityDateTime: time });
  await denied("items.activity", { ...chosen, limit: 1 });
  await denied("lists.activity", { ...args, filter: "all" });
});

test("the library item exception cannot be reused to request content or skip ancestry checks", () => {
  const read = pendingSiteReads.find(r => r.operation.op === "sharepoint.items.file");
  assert(read);
  const { operation, transport } = read;
  const spec = {
    ...transport, method: "GET", effect: "read", paging: "single", version: "v1.0", op: operation.op,
    topic: operation.topic, source: operation.source, label: operation.label, revision: "1", terms: operation.terms,
    description: read.right.description, example: { siteId: site.id, listId: list.id, itemId: "7" },
    fields: JSON.parse(transport.projection), ...JSON.parse(transport.preconditions),
  };
  const valid = defineRead(spec).plan(spec.example, { tid });
  assert.equal(valid.url.pathname, "/" + listPath + "/items/7/driveItem");
  for (const override of [
    { scope: "Files.Read.All" }, { path: spec.path + "/content" }, { operationId: "sites.GetDrive" },
    { localItem: undefined }, { matchArgs: {} }, { fields: { ...spec.fields, webUrl: "string" } },
    { consumes: { ...spec.consumes, siteId: { kind: "sharepoint.site", from: ["sharepoint.sites.search"] } } },
  ]) assert.throws(() => defineRead({ ...spec, ...override }));
});

test("general taxonomy requires an exact global group name and rechecks the set's group before traversal", async t => {
  const { reader, grant, respond, followed, calls, read, denied } = fixture(t);
  const group = { id: other, displayName: "Children's books", scope: "global", parentSiteId: null };
  const name = group.displayName;
  const base = "beta/termStore";
  const op = "sharepoint.terms.";
  const load = async (key: string, args: object, response: object) => {
    respond(response);
    return (await reader.read(grant, op + key, args)).items[0]!;
  };
  await denied("terms.groups", {});
  await denied("terms.groups", { name: " " });
  for (const patch of [{ scope: "siteCollection" }, { scope: "system" }, { parentSiteId: undefined }, { displayName: "Other" }]) {
    await assert.rejects(load("groups", { name }, { value: [{ ...group, ...patch }] }), { code: "provider_error" });
  }
  const siteOwned = { ...group, scope: "global", parentSiteId: site.id };
  await assert.rejects(load("groups", { name }, { value: [siteOwned] }), { code: "provider_error" });
  const match = await load("groups", { name }, { value: [group] });
  assert.ok(!("parentSiteId" in match));
  const groupId = match.id;
  const url = new URL(calls.at(-1)!.url);
  assert.equal(url.pathname, "/" + base + "/groups");
  assert.equal(url.searchParams.get("$select"), "id,displayName,scope,parentSiteId");
  assert.equal(url.searchParams.get("$filter"), "displayName eq 'Children''s books'");
  assert.equal(url.searchParams.get("$top"), "5");
  assert.match(String(groupId), /^ref_/);
  const siteArgs = await followed();
  const local = await read("taxonomy.groups", siteArgs, root + "/termStore/groups", "id,displayName,scope", group);
  await denied("terms.sets", { groupId: local.id });
  await denied("taxonomy.sets", { ...siteArgs, groupId });
  await denied("terms.sets", { groupId: other });
  for (const row of [siteOwned, { ...group, parentSiteId: undefined }]) {
    await assert.rejects(load("group", { groupId }, row), { code: "provider_error" });
  }
  const checked = await load("group", { groupId }, group);
  assert.equal(new URL(calls.at(-1)!.url).searchParams.get("$select"), "id,displayName,scope,parentSiteId");
  assert.ok(!("parentSiteId" in checked));
  assert.equal(checked.id, groupId);
  const set = { id: collection, localizedNames: [{ languageTag: "en-US", name: "Fiction" }] };
  const picked = { groupId, setId: (await load("sets", { groupId }, { value: [set] })).id };
  await denied("terms.terms", picked);
  for (const parentGroup of [undefined, siteOwned, { ...group, parentSiteId: undefined }, { ...group, id: web }, { ...group, scope: "siteCollection" }]) {
    await assert.rejects(load("set", picked, { ...set, parentGroup }), { code: "provider_error" });
  }
  const verifiedSet = await load("set", picked, { ...set, parentGroup: group });
  assert.ok(!("parentGroup" in verifiedSet) && !("parentSiteId" in verifiedSet));
  const setId = verifiedSet.id;
  assert.equal(new URL(calls.at(-1)!.url).searchParams.get("$expand"), "parentGroup($select=id,scope,parentSiteId)");
  const args = { groupId, setId };
  const rootTerm = { id: web, labels: [{ name: "Mystery", languageTag: "en", isDefault: true, hidden: "PRIVATE" }] };
  const termId = (await load("terms", args, { value: [rootTerm] })).id;
  const selected = { ...args, termId };
  const child = { ...rootTerm, id: tid };
  const branch = { ...args, termId: (await load("children", selected, { value: [child] })).id };
  await assert.rejects(load("children", branch, { value: [child] }), { code: "provider_error" });
  const next = (await load("children", branch, { value: [{ ...child, id: list.id }] })).id;
  assert.match(String(next), /^ref_/);
  for (const key of ["term", "groupTerm"]) {
    const result = await load(key, branch, child);
    assert.equal(result.id, branch.termId);
    assert.doesNotMatch(JSON.stringify(result), /PRIVATE/);
    assert.equal(new URL(calls.at(-1)!.url).pathname, "/" + base +
      (key === "groupTerm" ? "/groups/" + other : "") + "/sets/" + collection + "/terms/" + tid);
  }
  const relation = { relationship: "reuse", fromTerm: { name: "PRIVATE" }, toTerm: { name: "PRIVATE" } };
  for (const [key, input] of [["relations", args], ["termRelations", branch]] as const) {
    assert.deepEqual(await load(key, input, { value: [relation] }), { relationship: "reuse" });
    await assert.rejects(load(key, input, { value: [{ relationship: "unknown" }] }), { code: "provider_error" });
  }
  await denied("terms.term", branch, { ...grant, rights: grant.rights.filter(r => r.id !== op + "groups") });
  await denied("terms.term", { ...branch, termId: web });
  await denied("terms.term", { ...branch, setId: picked.setId });
  await denied("terms.term", { setId, termId });
  const languages = { defaultLanguageTag: "en", languageTags: ["en", "es"] };
  assert.deepEqual(await load("languages", {}, languages), languages);
});

test("general taxonomy pins group filters, reference families, projections and beta selectors", () => {
  for (const spec of generalTermSpecs()) {
    const full = { ...spec, label: { en: "Test", ja: "Test", es: "Test" }, description: "Test", terms: "Test",
      example: Object.fromEntries(Object.keys("args" in spec ? spec.args : {}).map(k => [k, k === "name" ? "Products" : web])) };
    assert.doesNotThrow(() => defineRead(full));
    for (const patch of [{ version: "v1.0" as const }, { path: "/sites/{site-id}/termStore" }, { filter: undefined },
      { scope: "TermStore.ReadWrite.All" }, { fields: { description: "string" as const } },
      { produces: { field: "id", kind: "sharepoint.taxonomy.groups" } }]) {
      assert.throws(() => defineRead({ ...full, ...patch }));
    }
  }
});

test("operation lookup requires a verified site, the right issuer, the full parent chain and a matching result", async t => {
  const { reader, grant, denied, followed, selectedSite, library, respond, read } = fixture(t);
  await denied("sites.operations", await followed());
  const parent = await selectedSite();
  const args = await library(parent);
  const row = { id: "contentTypeCopy,0x010100298A15181454D84EBB62EDD7559FCBFE", status: "running",
    type: "contentTypeCopy", statusDetail: "PRIVATE", resourceLocation: "PRIVATE", resourceId: "PRIVATE" };
  const select = "id,status,type,percentageComplete,createdDateTime,lastActionDateTime";
  const operationId = (await read("sites.operations", parent, root + "/operations", select, row)).id;
  const local = (await read("lists.operations", args, listPath + "/operations", select, row)).id;
  const suffix = "/operations/" + encodeURIComponent(row.id);
  const chosen = { ...parent, operationId };
  assert.equal((await read("sites.operation", chosen, root + suffix, select, row, true)).id, operationId);
  await read("lists.operation", { ...args, operationId: local }, listPath + suffix, select, row, true);
  await denied("sites.operation", { ...parent, operationId: row.id });
  await denied("sites.operation", { ...parent, operationId: local });
  await denied("lists.operation", { ...args, operationId });
  await denied("sites.operation", chosen, { ...grant, rights: grant.rights.filter(r => r.id !== "sharepoint.sites.operations") });
  for (const bad of [{ ...row, id: "other" }, { ...row, error: { message: "PRIVATE" } }]) {
    respond(bad);
    await assert.rejects(reader.read(grant, "sharepoint.sites.operation", chosen), { code: "provider_error" });
  }
  for (const id of ["..", "contentTypeCopy,0x01/x", "contentTypeCopy,0x01?expand", "other,0x0101", "%2F"]) {
    respond({ value: [{ ...row, id }] });
    await assert.rejects(reader.read(grant, "sharepoint.sites.operations", parent), { code: "provider_error" });
  }
});

test("list titles and historical titles each require consent and only expand Title", async t => {
  const { reader, grant, calls, read, denied, selectedSite, library, respond } = fixture(t);
  const args = await library(await selectedSite());
  const entry = { id: "7", lastModifiedDateTime: time, fields: { Title: "Design", Customer: "PRIVATE" }, webUrl: "PRIVATE" };
  respond({ value: [entry] });
  const titles = await reader.read(grant, "sharepoint.items.titles", args);
  assert.deepEqual(titles.items, [{ lastModifiedDateTime: time, fields: { Title: "Design" } }]);
  assert.equal(calls.at(-1)?.url, "https://graph.microsoft.com/" + listPath + "/items?%24expand=fields%28select%3DTitle%29");
  await denied("items.titles", { ...args, expand: "fields" });
  await denied("items.titles", args, { ...grant, rights: grant.rights.filter(r => r.id !== "sharepoint.items.titles") });
  respond({ value: Array(11).fill(entry) });
  await assert.rejects(reader.read(grant, "sharepoint.items.titles", args), { code: "too_large" });
  const item = await read("items.list", args, listPath + "/items", "", entry);
  const chosen = { ...args, itemId: item.id };
  const path = listPath + "/items/7/versions";
  const earlier = { ...entry, id: "3.0", fields: { Title: "Draft", Customer: "PRIVATE" } };
  const versionId = (await read("versions.list", chosen, path, "id,lastModifiedDateTime", earlier)).id;
  const selected = { ...chosen, versionId };
  respond(earlier);
  const title = await reader.read(grant, "sharepoint.versions.title", selected);
  assert.deepEqual(title.items, [{ id: versionId, lastModifiedDateTime: time, fields: { Title: "Draft" } }]);
  assert.equal(calls.at(-1)?.url, "https://graph.microsoft.com/" + path +
    "/3.0?%24select=id%2ClastModifiedDateTime&%24expand=fields%28select%3DTitle%29");
  await denied("versions.title", { ...selected, versionId: "3.0" });
  for (const change of [{ id: "4.0" }, { fields: {} }, { fields: { Title: "Old", title: "New" } }]) {
    respond({ ...earlier, ...change });
    await assert.rejects(reader.read(grant, "sharepoint.versions.title", selected), { code: "provider_error" });
  }
});

test("column formatting is separate for site and list columns and excludes defaults and formulas", async t => {
  const { read, denied, selectedSite, library } = fixture(t);
  const parent = await selectedSite();
  const args = await library(parent);
  const row = { id: other, name: "Rate", number: { displayAs: "percentage", minimum: 0, maximum: 1, extra: "PRIVATE" },
    calculated: { formula: "PRIVATE" } };
  const select = "id,name,displayName,required,readOnly";
  const siteColumn = await read("columns.site", parent, root + "/columns", select, row);
  const local = await read("columns.list", args, listPath + "/columns", select, row);
  const fields = "id,name,displayName,number,dateTime,currency";
  const detail = await read("columns.siteFormat", { ...parent, columnId: siteColumn.id }, root + "/columns/" + other, fields, row, true);
  assert.deepEqual(detail.number, { displayAs: "percentage", minimum: 0, maximum: 1 });
  const data = await read("columns.listFormat", { ...args, columnId: local.id }, listPath + "/columns/" + other, fields,
    { id: other, name: "Date", dateTime: { format: "dateOnly", extra: "PRIVATE" } }, true);
  assert.deepEqual(data.dateTime, { format: "dateOnly" });
  await denied("columns.listFormat", { ...args, columnId: siteColumn.id });
  await denied("columns.siteFormat", { ...parent, columnId: local.id });
});

test("page position queries use only verified page, section and column references and discard HTML", async t => {
  const { calls, reader, grant, read, denied, selectedSite, respond } = fixture(t);
  const parent = await selectedSite();
  const article = await read("pages.articles", parent, root + "/pages/microsoft.graph.sitePage",
    pageSelect + ",promotionKind,showComments", { id: other, title: "Home" });
  const page = { ...parent, pageId: article.id };
  const path = root + "/pages/" + other + "/microsoft.graph.sitePage";
  const sections = path + "/canvasLayout/horizontalSections";
  const section = await read("pages.sections", page, sections, "id,layout,emphasis", { id: "1", layout: "oneColumn" });
  const selected = { ...page, sectionId: section.id };
  const column = await read("pages.columns", selected, sections + "/1/columns", "id,width", { id: "2", width: 12 });
  const args = { ...selected, columnId: column.id };
  respond({ value: [{ "@odata.type": "#microsoft.graph.textWebPart", innerHtml: "PRIVATE", data: { title: "PRIVATE" } },
    { "@odata.type": "#microsoft.graph.standardWebPart", data: { title: "News", properties: "PRIVATE" } }] });
  for (const [name, values, route] of [
    ["verticalPartsAt", page, path.replace("sitePage", "sitepage") + "/getWebPartsByPosition?isInVerticalSection=true"],
    ["columnPartsAt", args, path.replace("v1.0", "beta") + "/getWebPartsByPosition?horizontalSectionId=1&columnId=2"],
  ] as const) {
    const result = await reader.read(grant, "sharepoint.pages." + name, values);
    assert.deepEqual(result.items, [{ kind: "text" }, { kind: "standard", data: { title: "News" } }]);
    assert.equal(calls.at(-1)?.url, "https://graph.microsoft.com/" + route);
  }
  await denied("pages.verticalPartsAt", { ...page, isInVerticalSection: false });
  await denied("pages.columnPartsAt", { ...args, sectionId: "1" });
  await denied("pages.columnPartsAt", { ...args, columnId: section.id });
  const otherSection = await read("pages.sections", page, sections, "id,layout,emphasis", { id: "2", layout: "oneColumn" });
  await denied("pages.columnPartsAt", { ...args, sectionId: otherSection.id });
  const bad = await read("pages.columns", selected, sections + "/1/columns", "id,width", { id: "3e4", width: 12 });
  await denied("pages.columnPartsAt", { ...args, columnId: bad.id });
  respond({ value: [{ "@odata.type": "#unknown", innerHtml: "PRIVATE" }] });
  await assert.rejects(reader.read(grant, "sharepoint.pages.columnPartsAt", args), { code: "provider_error" });
});

test("held site navigation pins its exact site issuer, query shape, scope and fields", () => {
  for (const spec of siteNavigationSpecs()) {
    const copy = { ...spec, label: { en: "test", es: "test", ja: "test" }, example: {}, terms: "", description: "" };
    for (const change of [{ scope: "Sites.ReadWrite.All" }, { fields: { webUrl: "string" as const } },
      { consumes: { ...spec.consumes, siteId: { kind: "sharepoint.site", from: ["sharepoint.sites.followed"] } } }]) {
      assert.throws(() => defineRead({ ...copy, ...change }), /Invalid site navigation/);
    }
  }
});

test("indexed page reads bind the occupant, container, grant and unmodified provider index across layout changes", async t => {
  const { reader, calls, grant, selectedSite, read, respond, denied } = fixture(t);
  const selected = await selectedSite();
  const pageId = (await read("pages.articles", selected, root + "/pages/microsoft.graph.sitePage",
    pageSelect + ",promotionKind,showComments", { id: other, title: "News" })).id;
  const page = { ...selected, pageId };
  const path = root + "/pages/" + other + "/microsoft.graph.sitePage/canvasLayout";
  const sections = path + "/horizontalSections";
  const sectionId = (await read("pages.sections", page, sections, "id,layout,emphasis", { id: "1", layout: "oneColumn" })).id;
  const section = { ...page, sectionId };
  const columns = sections + "/1/columns";
  const columnId = (await read("pages.columns", section, columns, "id,width", { id: "2", width: 12 })).id;
  const different = (await read("pages.columns", section, columns, "id,width", { id: "3", width: 6 })).id;
  const column = { ...section, columnId };
  const row = { id: web, "@odata.type": "#microsoft.graph.standardWebPart", innerHtml: "PRIVATE",
    data: { dataVersion: "2", title: "News", properties: "PRIVATE" } };
  const changed = { ...row, id: collection };
  const verticalPath = path + "/verticalSection/webparts";
  const columnPath = columns + "/2/webparts";
  const verticalPart = (await read("pages.verticalParts", page, verticalPath, "", row)).id;
  const columnPart = (await read("pages.columnParts", column, columnPath, "", row)).id;
  const positioned = { isInVerticalSection: false, horizontalSectionId: 1, columnId: 2 };
  const sidebar = { isInVerticalSection: true };
  for (const [kind, container, url, partId, wrong, position] of [
    ["vertical", page, verticalPath, verticalPart, columnPart, sidebar],
    ["column", column, columnPath, columnPart, verticalPart, positioned],
  ] as const) {
    const detail = "pages." + kind + "PartAtIndex";
    const lookup = "pages." + kind + "PositionAtIndex";
    const args = { ...container, partId, index: 1 };
    const expected = "https://graph.microsoft.com/" + url + "/1";
    for (const index of [-1, 10, 0.1, "1", "../1", web]) await denied(detail, { ...args, index });
    for (const foreign of [web, wrong]) await denied(detail, { ...args, partId: foreign });
    if (kind === "column") await denied(detail, { ...args, columnId: different });
    for (const invalid of [{ value: changed }, { ...row, Id: collection }, { value: row, id: collection }]) {
      respond(invalid);
      await assert.rejects(reader.read(grant, "sharepoint." + detail, args), { code: "provider_error" });
    }
    respond({ value: row });
    const result = await reader.read(grant, "sharepoint." + detail, args);
    assert.equal(calls.at(-1)?.url, expected);
    const receipt = result.items[0]?.id;
    assert.match(String(receipt), /^ref_/);
    assert.deepEqual(result.items, [{ id: receipt, kind: "standard", data: { title: "News", dataVersion: "2" }, webPartIndex: 1 }]);
    const verified = { ...container, partId: receipt };
    await denied(lookup, { ...verified, index: 2 });
    await denied(lookup, { ...verified, partId });
    await denied(lookup, verified, { ...grant, rights: grant.rights.filter(r => r.id !== "sharepoint." + detail) });
    if (kind === "column") await denied(lookup, { ...verified, columnId: different });
    const sequence = (...responses: object[]) => respond(() => responses.shift());
    for (const spelling of ["webPartIndex", "webpartIndex"]) {
      sequence(row, { ...position, [spelling]: 1, sensitive: "PRIVATE" }, { value: row });
      const current = await reader.read(grant, "sharepoint." + lookup, verified);
      assert.deepEqual(calls.slice(-3).map(c => c.url), [expected, expected + "/getPositionOfWebPart", expected]);
      assert.deepEqual(current.items, [{ ...position, webPartIndex: 1 }]);
    }
    const valid = { ...position, webPartIndex: 1 };
    for (const bad of [{ ...valid, id: collection }, { ...valid, ColumnId: 3 }, { ...valid, webPartIndex: 2 }, { ...valid, webpartIndex: 1 }, { ...valid, columnId: 7 },
      { ...valid, horizontalSectionId: 2 }, { ...valid, isInVerticalSection: !position.isInVerticalSection }]) {
      sequence(row, bad, row);
      await assert.rejects(reader.read(grant, "sharepoint." + lookup, verified), { code: "provider_error" });
    }
    sequence(changed);
    const before = calls.length;
    await assert.rejects(reader.read(grant, "sharepoint." + lookup, verified), { code: "provider_error" });
    assert.equal(calls.length, before + 1);
    sequence(row, valid, changed);
    await assert.rejects(reader.read(grant, "sharepoint." + lookup, verified), { code: "provider_error" });
    assert.equal(calls.length, before + 4);
  }
});

test("fifth reference allowance is restricted to exact column web part contracts", () => {
  for (const spec of placementSpecs()) {
    const keys = Object.keys(spec.consumes);
    if (keys.length !== 5) continue;
    const op = spec.documentation === "webpart-get" ? "sharepoint.pages.columnPartAtIndex" : "sharepoint.pages.columnPositionAtIndex";
    validateConsumers(spec.consumes, keys, op);
    assert.throws(() => validateConsumers(spec.consumes, keys));
    assert.throws(() => validateConsumers(spec.consumes, keys, "teams.replyHostedItem"));
    for (const change of [{ from: ["sharepoint.pages.parts"] }, { parents: ["siteId", "pageId"] }]) {
      const consumes = { ...spec.consumes, partId: { ...spec.consumes.partId, ...change } };
      assert.throws(() => validateConsumers(consumes, keys, op));
      assert.throws(() => defineRead({ ...spec, consumes, example: {}, description: "", terms: "",
        label: { en: "test", es: "test", ja: "test" } }), /Invalid indexed page contract/);
    }
  }
});

const team = { id: other, "@odata.type": "#microsoft.graph.group", displayName: "Product", groupTypes: ["Unified"] };
const localGroup = { id: "aaaaaaaa-1111-4111-8111-111111111111", displayName: "Product", scope: "siteCollection", parentSiteId: site.id };
const localSet = { id: "bbbbbbbb-1111-4111-8111-111111111111", localizedNames: [{ name: "Areas", languageTag: "en" }],
  parentGroup: localGroup };
const localTerm = { id: "cccccccc-1111-4111-8111-111111111111", labels: [{ name: "Doors", languageTag: "en", isDefault: true }],
  descriptions: ["PRIVATE"], set: { id: "PRIVATE" } };
const pageOf = (row: object) => ({ value: [row] });

async function vocabularyFixture(t: TestContext, owned: boolean) {
  const f = fixture(t);
  const { reader, calls, respond, selectedSite } = f;
  const authorities: string[] = [];
  const grant: GraphGrant = { ...f.grant, async dispatch(op, prepare) {
    authorities.push(op);
    return prepare("synthetic")();
  } };
  function queue(...rows: object[]) { respond(() => rows.shift()); }
  const prefix = owned ? "sharepoint.groupSite." : "sharepoint.localTerms.";
  const membership = "mail.groups.memberships";
  const groupRoot = "sharepoint.groupSite.root";
  let selected: { siteId: unknown; ownerId?: unknown };
  if (owned) {
    queue({ value: [team, { ...team, id: collection }] });
    const [current, alternate] = (await reader.read(grant, membership, {})).items;
    const ownerId = current?.id;
    queue(pageOf(team), site, pageOf(team));
    const siteId = (await reader.read(grant, groupRoot, { ownerId })).items[0]?.id;
    assert.deepEqual(authorities.slice(-3), [membership, groupRoot, membership]);
    assert.equal(new URL(calls.at(-2)!.url).pathname, "/v1.0/groups/" + team.id + "/sites/root");
    selected = { ownerId, siteId };
    await f.denied("groupSite.groups", { ownerId: alternate?.id, siteId, name: "Product" });
    await f.denied("localTerms.groups", { siteId, name: "Product" });
  } else {
    selected = await selectedSite();
  }
  const context = owned ? [pageOf(team), site] : [site];
  const issuers = owned ? [membership, groupRoot] : ["sharepoint.sites.get"];
  async function use(action: string, args: object, row: object, verify?: "group" | "set") {
    const checks = verify ? [...context, verify === "group" ? localGroup : localSet] : context;
    const rights = verify ? [...issuers, prefix + verify] : issuers;
    queue(...checks, row, ...checks);
    const before = calls.length;
    const result = await reader.read(grant, prefix + action, args);
    assert.deepEqual(authorities.slice(-2 * rights.length - 1), [...rights, prefix + action, ...rights]);
    assert.equal(calls.length - before, rights.length * 2 + 1);
    for (const request of calls.slice(before)) {
      assert.equal(request.method, "GET");
      assert.equal(request.body, null);
      assert.doesNotMatch(request.url, /groups\/[^/]+\/sites\/[^/]+\/termStore|\/termStores\//);
    }
    const url = new URL(calls[before + rights.length]!.url);
    assert(url.pathname.startsWith("/" + root + "/termStore"));
    assert.doesNotMatch(JSON.stringify(result), /PRIVATE|parentSiteId|sharepoint\.com|tenantId|groupTypes|@odata|111111111111/);
    return { url, item: result.items[0]! };
  }
  return { ...f, grant, selected, context, use, queue, prefix };
}

for (const owned of [false, true]) {
  test((owned ? "group" : "selected") + " site vocabulary checks every parent independently and never exports ownership evidence", async t => {
    const { selected, use, context, reader, grant, denied, queue, prefix } = await vocabularyFixture(t, owned);
    const lang = await use("languages", selected, { defaultLanguageTag: "en-US", id: "PRIVATE" });
    assert.deepEqual(lang.item, { defaultLanguageTag: "en-US" });
    const find = await use("groups", { ...selected, name: "Product" }, pageOf(localGroup));
    assert.equal(find.url.searchParams.get("$filter"), "displayName eq 'Product'");
    assert.equal(find.url.searchParams.get("$select"), "id,displayName,scope,parentSiteId");
    assert.equal(find.url.searchParams.get("$top"), "5");
    const first = { ...selected, groupId: find.item.id };
    const action = owned ? "groupSite." : "localTerms.";
    await denied(action + "sets", first);
    const groupId = (await use("group", first, localGroup)).item.id;
    const group = { ...selected, groupId };
    const listed = (await use("sets", group, pageOf(localSet), "group")).item.id;
    await denied(action + "terms", { ...group, setId: listed });
    const checked = await use("set", { ...group, setId: listed }, localSet);
    assert.equal(checked.url.searchParams.get("$expand"), "parentGroup($select=id,scope,parentSiteId)");
    const set = { ...group, setId: checked.item.id };
    const termId = (await use("terms", set, pageOf(localTerm), "set")).item.id;
    const term = { ...set, termId };
    const child = { ...localTerm, id: "dddddddd-1111-4111-8111-111111111111" };
    const narrower = (await use("children", term, pageOf(child), "set")).item.id;
    const detail = await use("term", { ...set, termId: narrower }, child, "set");
    assert.equal(detail.item.id, narrower);
    const explicit = await use("groupTerm", term, localTerm, "set");
    assert.equal(explicit.url.pathname, "/" + root + "/termStore/groups/" + localGroup.id +
      "/sets/" + localSet.id + "/terms/" + localTerm.id);
    for (const key of ["relations", "termRelations"]) {
      const result = await use(key, key === "relations" ? set : term, pageOf({ relationship: "pin", fromTerm: "PRIVATE" }), "set");
      assert.deepEqual(result.item, { relationship: "pin" });
    }
    await denied(action + "term", { ...term, termId: localTerm.id });
    await denied(action + "term", { ...term, groupId: find.item.id });
    for (const remove of [prefix + "set", prefix + "group", ...(owned ? ["mail.groups.memberships", prefix + "root"] : ["sharepoint.sites.get"])]) {
      await denied(action + "term", term, { ...grant, rights: grant.rights.filter(right => right.id !== remove) });
    }
    queue(...context, localSet, localTerm, ...context, { ...localSet, parentGroup: { ...localGroup, id: other } });
    await assert.rejects(reader.read(grant, prefix + "term", term), { code: "provider_error" });
    queue(...context, { ...localSet, parentGroup: { ...localGroup, scope: "global" } });
    await assert.rejects(reader.read(grant, prefix + "term", term), { code: "provider_error" });
  });
}

test("group site rejects missing ownership, foreign sites, a changed group root or lost membership", async t => {
  const { selected, context, reader, grant, queue, prefix } = await vocabularyFixture(t, true);
  const query = { ...selected, name: "Product" };
  for (const patch of [{ scope: "global" }, { scope: "system" }, { scope: undefined }, { parentSiteId: undefined },
    { parentSiteId: null }, { parentSiteId: site.id.replace(web, other) }, { displayName: "Other" }]) {
    queue(...context, pageOf({ ...localGroup, ...patch }), ...context);
    await assert.rejects(reader.read(grant, prefix + "groups", query), { code: "provider_error" });
  }
  for (const after of [[{ value: [] }], [pageOf({ ...team, groupTypes: [] })],
    [pageOf(team), { ...site, id: site.id.replace(web, other) }],
    [pageOf(team), { ...site, sharepointIds: { ...site.sharepointIds, tenantId: other } }]]) {
    queue(...context, pageOf(localGroup), ...after);
    await assert.rejects(reader.read(grant, prefix + "groups", query), { code: "provider_error" });
  }
  queue(pageOf(team), { ...site, sharepointIds: { ...site.sharepointIds, tenantId: other } }, pageOf(team));
  await assert.rejects(reader.read(grant, prefix + "root", { ownerId: selected.ownerId }), { code: "provider_error" });
});

test("vocabulary contracts reject substituted owners, unrestricted fields and imprecise five-reference exceptions", () => {
  for (const spec of vocabularySpecs()) {
    const keys = Object.keys(spec.consumes);
    const consumes = { ...spec.consumes, ownerId: { kind: "mail.group", from: ["other"] } };
    if (keys.length === 5) {
      assert.throws(() => validateConsumers(spec.consumes, keys));
      assert.throws(() => validateConsumers(consumes, keys, { vocabulary: spec.op }));
    }
    for (const change of [{ consumes }, { fields: { description: "string" as const } }, { scope: "TermStore.ReadWrite.All" }]) {
      assert.throws(() => defineRead({ ...spec, ...change, label: { en: "test", es: "test", ja: "test" },
        terms: "", description: "", example: {} }), /Invalid site vocabulary contract/);
    }
  }
});
