import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { reads } from "../../src/reads/onenote.ts";
import { MailReader, type GraphGrant } from "../../src/transport.ts";

const notebook = { id: "1-00000000-0000-4000-8000-000000000010", displayName: "Travel", isDefault: true, isShared: true, userRole: "Owner" };
const group = { id: "1-group", displayName: "Europe" };
const child = { id: "1-child", displayName: "Spain" };
const section = { id: "1-section", displayName: "Madrid", isDefault: false };
const page = { id: "1-page", title: "Itinerary", lastModifiedDateTime: "2026-10-10T16:00:00Z" };
const dates = { createdDateTime: null, lastModifiedDateTime: page.lastModifiedDateTime };
const hidden = {
  "@odata.id": "hidden", self: "hidden", webUrl: "hidden", links: { oneNoteClientUrl: { href: "hidden" } },
  createdBy: { user: { id: "hidden" } }, createdByAppId: "hidden", contentUrl: "hidden", content: "<html>hidden</html>",
  resources: ["hidden"], pagesUrl: "hidden", attachments: ["hidden"], sections: ["hidden"], userTags: ["hidden"],
};
const books = "/notebooks";
const book = books + "/" + notebook.id;
const groups = "/sectionGroups";
const sections = "/sections";
const pages = "/pages";
const rootQuery = { $select: "id,displayName,isShared,isDefault,userRole", $top: "5", $filter: "userRole eq 'Owner'" };
const sectionQuery = { $select: "id,displayName,isDefault", $top: "5", $expand: "parentNotebook" };
const groupQuery = { $select: "id,displayName", $top: "5", $expand: "parentNotebook" };
const pageQuery = { $select: "id,title,lastModifiedDateTime", $top: "5", $expand: "parentSection" };

function fixture(t: TestContext) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const records = new Map<string, string>();
  const reader = new MailReader(() => ({
    async put(_, value) {
      const key = String(records.size + 1).padStart(30, "a");
      records.set(key, value);
      return key;
    },
    async get(_, key) { return records.get(key); },
  }), { exec(query, ...args) { return db.prepare(query).all(...args); } }, reads);
  const grant: GraphGrant = {
    identity: { tid: "tenant", oid: "subject" }, clientId: "client", lineage: "test", generation: 1,
    revision: 1, rev: "current", policyVersion: "v1", rights: reads.map(r => r.right),
    recheck() {}, async dispatch(_, prepare) { return prepare("synthetic")(); },
  };
  let reply: unknown;
  const calls: Request[] = [];
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    calls.push(request);
    return reply instanceof Response ? reply : Response.json(reply);
  });
  async function request(op: string, args: object, path: string, query: Record<string, string>,
    row: object, expected: object, next?: string, cursor?: string) {
    reply = query.$top ? { value: [{ ...hidden, ...row }], "@odata.nextLink": next } : { ...hidden, ...row };
    const before = calls.length;
    const result = await reader.read(grant, "onenote." + op, args, cursor);
    assert.equal(calls.length, before + 1);
    const call = calls[before];
    assert.ok(call);
    const url = new URL(call.url);
    assert.equal(call.method, "GET");
    assert.equal(call.body, null);
    assert.equal(call.redirect, "manual");
    assert.equal(url.origin + url.pathname, "https://graph.microsoft.com/v1.0/me/onenote" + path);
    assert.deepEqual(Object.fromEntries(url.searchParams), query);
    const id = result.items[0]?.id;
    assert.ok(typeof id === "string" && id.startsWith("ref_"));
    assert.deepEqual(result.items, [{ id, ...expected }]);
    assert.equal(result.complete, !next);
    return { id, cursor: result.cursor };
  }
  async function denied(op: string, args: object, actor = grant, cursor?: string) {
    const before = calls.length;
    await assert.rejects(reader.read(actor, "onenote." + op, args, cursor));
    assert.equal(calls.length, before);
  }
  async function reject(op: string, args: object, response: object) {
    reply = response;
    const before = calls.length;
    await assert.rejects(reader.read(grant, "onenote." + op, args), { code: "provider_error" });
    assert.equal(calls.length, before + 1);
  }
  async function root() {
    const { id } = await request("notebooks", {}, books, rootQuery, notebook,
      { displayName: "Travel", isShared: true, isDefault: true });
    return { notebookId: id };
  }
  async function text(pageId: string, response: Response, op = "onenote.text") {
    reply = response;
    const before = calls.length;
    try {
      return await reader.read(grant, op, { pageId });
    } finally {
      assert.equal(calls.length, before + 1);
      const call = calls[before];
      assert.ok(call);
      assert.equal(call.method, "GET");
      assert.equal(call.redirect, "manual");
      assert.equal(call.url, "https://graph.microsoft.com/v1.0/me/onenote/pages/1-page/content");
      assert.equal(call.headers.get("accept"), "text/html");
    }
  }
  return { request, root, denied, reject, grant, text };
}

test("OneNote owner access follows nested groups to page metadata with sealed IDs and explicit parent checks", async t => {
  const { request, root, denied, grant } = fixture(t);
  const selected = await root();
  await request("notebook", selected, book, { $select: "id,displayName,isShared,isDefault,createdDateTime,lastModifiedDateTime,userRole" },
    { ...notebook, ...dates }, { id: selected.notebookId, displayName: "Travel", isShared: true, isDefault: true, ...dates });
  const { id: groupId } = await request("notebookGroups", selected, book + groups, groupQuery,
    { ...group, parentNotebook: notebook }, { displayName: "Europe" });
  const { id: nested } = await request("childGroups", { groupId }, groups + "/1-group" + groups,
    { ...groupQuery, $expand: "parentSectionGroup" }, { ...child, parentSectionGroup: group }, { displayName: "Spain" });
  await request("group", { groupId: nested }, groups + "/1-child", { $select: "id,displayName,createdDateTime,lastModifiedDateTime" },
    { ...child, ...dates }, { id: nested, displayName: "Spain", ...dates });
  const { id: sectionId } = await request("groupSections", { groupId: nested }, groups + "/1-child" + sections,
    { ...sectionQuery, $expand: "parentSectionGroup" }, { ...section, parentSectionGroup: child }, { displayName: "Madrid", isDefault: false });
  await request("section", { sectionId }, sections + "/1-section",
    { $select: "id,displayName,isDefault,createdDateTime,lastModifiedDateTime" },
    { ...section, ...dates }, { id: sectionId, displayName: "Madrid", isDefault: false, ...dates });
  const { id: pageId } = await request("pages", { sectionId }, sections + "/1-section" + pages, pageQuery,
    { ...page, parentSection: section }, { title: "Itinerary", lastModifiedDateTime: dates.lastModifiedDateTime });
  await request("page", { pageId }, pages + "/1-page", { $select: "id,title,lastModifiedDateTime,createdDateTime" },
    { ...page, ...dates }, { id: pageId, title: "Itinerary", ...dates });
  for (const missing of ["notebooks", "notebookGroups", "childGroups", "groupSections", "pages", "page"]) {
    await denied("page", { pageId }, { ...grant, rights: grant.rights.filter(r => r.id !== "onenote." + missing) });
  }
});

test("OneNote rejects weaker roles, mismatched resource IDs and unrelated parent references", async t => {
  const { root, request, denied, reject, grant } = fixture(t);
  const selected = await root();
  for (const userRole of ["Reader", "Contributor", "None", "owner", null, undefined, {}]) {
    await reject("notebooks", {}, { value: [notebook, { ...notebook, userRole, isShared: false }] });
    await reject("notebook", selected, { ...notebook, ...dates, userRole });
  }
  await request("notebooks", {}, books, rootQuery, { ...notebook, isShared: false, displayName: null },
    { displayName: null, isShared: false, isDefault: true });
  await reject("notebooks", {}, { value: [{ ...notebook, id: "../users/other" }] });
  await reject("notebook", selected, { ...notebook, ...dates, id: "other" });
  await reject("notebookGroups", selected, { value: [{ ...group, parentNotebook: { id: "other" } }] });
  await reject("notebookSections", selected, { value: [section] });
  const { id: groupId } = await request("notebookGroups", selected, book + groups, groupQuery,
    { ...group, parentNotebook: notebook }, { displayName: "Europe" });
  await reject("childGroups", { groupId }, { value: [{ ...child, parentSectionGroup: child }] });
  await reject("groupSections", { groupId }, { value: [{ ...section, parentSectionGroup: child }] });
  const { id: sectionId } = await request("notebookSections", selected, book + sections, sectionQuery,
    { ...section, parentNotebook: notebook }, { displayName: "Madrid", isDefault: false });
  await reject("pages", { sectionId }, { value: [{ ...page, parentSection: { id: "other" } }] });
  await reject("pages", { sectionId }, { value: [{ ...page, parentSection: section, title: "x".repeat(4097) }] });
  await reject("pages", { sectionId }, { value: [{ ...page, parentSection: section, id: "1%2Fother" }] });
  await denied("pages", { sectionId: groupId });
  await denied("pages", { sectionId }, { ...grant, identity: { ...grant.identity, oid: "other" } });
  await denied("page", { pageId: page.id });
  await denied("notebookSections", { notebookId: notebook.id });
  await denied("notebooks", { userRole: "Reader" });
  await denied("notebooks", { tenantId: "other" });
  await denied("notebooks", { limit: 11 });
  await denied("pages", { sectionId, expand: "content" });
});

test("OneNote pages use bounded skip continuations with the same section and selected parent", async t => {
  const { request, root, reject, denied } = fixture(t);
  const selected = await root();
  const { id: sectionId } = await request("notebookSections", selected, book + sections, sectionQuery,
    { ...section, parentNotebook: notebook }, { displayName: "Madrid", isDefault: false });
  const args = { sectionId, limit: 1 };
  const query = { ...pageQuery, $top: "1" };
  const row = { ...page, parentSection: section };
  const expected = { title: "Itinerary", lastModifiedDateTime: dates.lastModifiedDateTime };
  const path = sections + "/1-section" + pages;
  const next = "https://graph.microsoft.com/v1.0/me/onenote" + path + "?" + new URLSearchParams(query) + "&$skip=1";
  const { cursor } = await request("pages", args, path, query, row, expected, next);
  assert.ok(cursor);
  await denied("pages", { sectionId, limit: 2 }, undefined, cursor);
  await request("pages", args, path, { ...query, $skip: "1" }, { ...row, id: "1-next", title: null },
    { ...expected, title: null }, undefined, cursor);
  for (const link of [next.replace("1-section", "other"), next.replace("$skip", "$skiptoken"),
    next.replace("parentSection", "parentNotebook"), next.replace("/me/", "/users/other/")]) {
    await reject("pages", args, { value: [row], "@odata.nextLink": link });
  }
  await reject("pages", args, { value: [row, row] });
});

test("OneNote text requires its own right and an owner-derived page, with strict HTML transport", async t => {
  const { root, request, denied, grant, text } = fixture(t);
  const { id: sectionId } = await request("notebookSections", await root(), book + sections, sectionQuery,
    { ...section, parentNotebook: notebook }, { displayName: "Madrid", isDefault: false });
  const { id: pageId } = await request("pages", { sectionId }, sections + "/1-section" + pages, pageQuery,
    { ...page, parentSection: section }, { title: page.title, lastModifiedDateTime: page.lastModifiedDateTime });
  const html = "<html><body><p>First</p><img src='https://example.test'><p>Second</p></body></html>";
  const headers = { "Content-Type": "text/html; charset=UTF-8" };
  assert.deepEqual(await text(pageId, new Response(html, { headers })), { items: [{ text: "First\nSecond" }], complete: true });
  for (const type of ["text/plain", "application/octet-stream", "text/html; charset=iso-8859-1", "text/html; x=1"]) {
    await assert.rejects(text(pageId, new Response(html, { headers: { "Content-Type": type } })), { code: "provider_error" });
  }
  await assert.rejects(text(pageId, new Response(new Uint8Array([0xff]), { headers })), { code: "provider_error" });
  await assert.rejects(text(pageId, new Response("x".repeat(65_537), { headers })), { code: "too_large" });
  await denied("sharedText", { pageId });
  await denied("text", { pageId: page.id });
  await denied("text", { pageId: sectionId });
  await denied("text", { pageId, includeIDs: true });
  for (const missing of ["notebooks", "notebookSections", "pages", "text"]) {
    await denied("text", { pageId }, { ...grant, rights: grant.rights.filter(r => r.id !== "onenote." + missing) });
  }
});

test("shared-in notebook roles, scopes and references stay separate through every metadata step", async t => {
  const { root, request, denied, reject, grant, text } = fixture(t);
  const owner = await root();
  const scope = "Notes.Read.All";
  const shared = { ...notebook, userRole: "Reader" };
  const sharedQuery = { ...rootQuery, $filter: "userRole eq 'Reader' or userRole eq 'Contributor'" };
  const { id: notebookId } = await request("sharedNotebooks", {}, books, sharedQuery, shared,
    { displayName: "Travel", isShared: true, isDefault: true });
  await request("sharedNotebook", { notebookId }, book, { $select: "id,displayName,isShared,isDefault,createdDateTime,lastModifiedDateTime,userRole" },
    { ...shared, userRole: "Contributor", ...dates }, { id: notebookId, displayName: "Travel", isShared: true, isDefault: true, ...dates });
  for (const row of [notebook, { ...shared, isShared: false }, { ...shared, isShared: null }, { ...shared, userRole: "None" }]) {
    await reject("sharedNotebooks", {}, { value: [row] });
    await reject("sharedNotebook", { notebookId }, { ...row, ...dates });
  }
  const { id: groupId } = await request("sharedNotebookGroups", { notebookId }, book + groups, groupQuery,
    { ...group, parentNotebook: shared }, { displayName: "Europe" });
  const { id: nested } = await request("sharedChildGroups", { groupId }, groups + "/1-group" + groups,
    { ...groupQuery, $expand: "parentSectionGroup" }, { ...child, parentSectionGroup: group }, { displayName: "Spain" });
  await request("sharedGroup", { groupId: nested }, groups + "/1-child", { $select: "id,displayName,createdDateTime,lastModifiedDateTime" },
    { ...child, ...dates }, { id: nested, displayName: "Spain", ...dates });
  await request("sharedNotebookSections", { notebookId }, book + sections, sectionQuery,
    { ...section, parentNotebook: shared }, { displayName: "Madrid", isDefault: false });
  const { id: sectionId } = await request("sharedGroupSections", { groupId: nested }, groups + "/1-child" + sections,
    { ...sectionQuery, $expand: "parentSectionGroup" }, { ...section, parentSectionGroup: child }, { displayName: "Madrid", isDefault: false });
  await request("sharedSection", { sectionId }, sections + "/1-section",
    { $select: "id,displayName,isDefault,createdDateTime,lastModifiedDateTime" },
    { ...section, ...dates }, { id: sectionId, displayName: "Madrid", isDefault: false, ...dates });
  const { id: pageId } = await request("sharedPages", { sectionId }, sections + "/1-section" + pages, pageQuery,
    { ...page, parentSection: section }, { title: "Itinerary", lastModifiedDateTime: dates.lastModifiedDateTime });
  await request("sharedPage", { pageId }, pages + "/1-page", { $select: "id,title,lastModifiedDateTime,createdDateTime" },
    { ...page, ...dates }, { id: pageId, title: "Itinerary", ...dates });
  const html = "<html><body><p>Shared text</p><a href='https://example.test'>hidden</a><object data='hidden'></object></body></html>";
  const response = new Response(html, { headers: { "content-type": "text/html" } });
  assert.deepEqual(await text(pageId, response, "onenote.sharedText"), { items: [{ text: "Shared text" }], complete: true });
  for (const missing of ["sharedNotebooks", "sharedGroupSections", "sharedPages", "sharedText"]) {
    await denied("sharedText", { pageId }, { ...grant, rights: grant.rights.filter(r => r.id !== "onenote." + missing) });
  }
  await denied("sharedText", { pageId: page.id });
  await denied("sharedText", { pageId, url: "https://example.test" });
  await denied("sharedNotebookSections", owner);
  await denied("notebookGroups", { notebookId });
  await denied("groupSections", { groupId });
  await denied("pages", { sectionId });
  await denied("page", { pageId });
  await denied("text", { pageId });
  await denied("sharedNotebooks", {}, { ...grant, rights: grant.rights.filter(r => !r.scopes.includes(scope)) });
  await denied("sharedPage", { pageId }, { ...grant, rights: grant.rights.filter(r => r.id !== "onenote.sharedNotebooks") });
});
