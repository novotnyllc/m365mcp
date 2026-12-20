import assert from "node:assert/strict";
import test from "node:test";
import { actionProof } from "./resolution-actions.ts";
import type { ChangeTransport } from "./resolution.ts";

const base = { version: "v1.0", method: "PATCH", target: "me", scope: "Notes.ReadWrite",
  authority: "onenote.appendPage", id: "onenote.appendPage", role: "change", paging: "single", effect: "write",
  path: "/me/onenote/pages/{onenotePage-id}/content", operationId: "v1.0:api/page-update.md#PATCH /me/onenote/pages/{}/content",
  projection: "{}", documentation: "page-update" } as const;

test("page appends require owner ancestry, a fixed body target and a fresh expanded parent", () => {
  const ids = { "onenotePage-id": "pageId" };
  const consumes = { notebookId: { kind: "onenote.notebook", from: ["onenote.notebooks"] },
    sectionId: { kind: "onenote.section", from: ["onenote.notebookSections"], parents: ["notebookId"] },
    pageId: { kind: "onenote.page", from: ["onenote.pages"], parents: ["sectionId"] } };
  const p = { ids, consumes, guard: "reread", notesAction: "appendPage", status: 204, encoding: "application/json",
    requiresRights: ["onenote.notebooks", "onenote.notebookSections", "onenote.pages"], fields: ["text"],
    fixed: { action: "append", target: "body" } };
  const t: ChangeTransport = { ...base, preconditions: JSON.stringify(p), preflights: [{
    ...base, id: base.id + ".preflight", role: "preflight", consumer: base.operationId, method: "GET", effect: "read",
    operationId: "me.onenote.GetPages", path: "/me/onenote/pages/{onenotePage-id}", documentation: "page-get",
    preconditions: JSON.stringify({ ids, consumes, userRole: "Owner", select: "id,title,lastModifiedDateTime",
      expand: "parentNotebook,parentSection" }),
    projection: JSON.stringify({ fields: ["id","title","lastModifiedDateTime"],
      parentNotebook: ["id","displayName","isShared","userRole"], parentSection: ["id","displayName"] }),
  }] };
  assert.equal(actionProof(t)?.sourceId, base.operationId);
  for (const change of [{ fixed: { action: "replace", target: "body" } }, { consumes: {} }, { fields: ["html"] }]) {
    assert.throws(() => actionProof({ ...t, preconditions: JSON.stringify({ ...p, ...change }) }));
  }
  assert.throws(() => actionProof({ ...t, preflights: [] }), /lookup/);
  assert.throws(() => actionProof({ ...t, id: "sharepoint.items.rename" }), /page/);
  assert.throws(() => actionProof({ ...t, id: "sharepoint.items.rename", preconditions: "{}" }), /title/);
});

test("personal notebook creation requires a private owner receipt and no caller-supplied parent", () => {
  const p = { guard: "create", notesAction: "createNotebook", ids: {}, consumes: {}, requiresRights: [],
    fields: ["displayName"], encoding: "application/json", status: 201 };
  const notebook = { ...base, method: "POST", path: "/me/onenote/notebooks", id: "onenote.createNotebook",
    authority: "onenote.createNotebook", scope: "Notes.Create", operationId: "me.onenote.CreateNotebooks",
    documentation: "onenote-post-notebooks", preflights: [], preconditions: JSON.stringify(p),
    projection: JSON.stringify({ id: "id", displayName: "string", userRole: "Owner", isShared: false }) };
  assert.equal(actionProof(notebook)?.checks.length, 0);
  assert.throws(() => actionProof({ ...notebook, projection: notebook.projection.replace("false", "true") }));
  assert.throws(() => actionProof({ ...notebook, preconditions: JSON.stringify({ ...p, fields: ["displayName", "userRole"] }) }));
  assert.throws(() => actionProof({ ...notebook, id: "onenote.createSection" }));
});

test("a title-only list item creation binds the site, list and generic-list column inspection", () => {
  const id = "sharepoint.items.create";
  const operationId = "sites.lists.CreateItems";
  const path = "/sites/{site-id}/lists/{list-id}";
  const p = { ids: { "site-id": "siteId", "list-id": "listId" }, guard: "reread", status: 201,
    fields: ["fields.Title"], args: { required: ["siteId", "listId", "title"], additionalProperties: false,
      properties: { siteId: {}, listId: {}, title: {} } },
    consumes: { siteId: { kind: "sharepoint.site", from: ["sharepoint.sites.followed", "sharepoint.sites.root", "sharepoint.sites.get"] },
      listId: { kind: "sharepoint.lists.list", from: ["sharepoint.lists.list"], parents: ["siteId"] } } };
  const write = { ...base, id, authority: id, scope: "Sites.ReadWrite.All", target: "sites", path: path + "/items",
    method: "POST", operationId, documentation: "listitem-create", projection: '{"id":"listItemId"}' };
  const t: ChangeTransport = { ...write, preconditions: JSON.stringify(p), preflights: [{
    ...write, id: id + ".preflight", role: "preflight", consumer: operationId, method: "GET", effect: "read",
    operationId: "sites.GetLists", path, documentation: "list-get",
    preconditions: JSON.stringify({ guard: "genericList", select: "id,name,list,system,sharepointIds",
      expand: "columns(select=id,name,displayName,readOnly,hidden,text)" }),
    projection: JSON.stringify(["id", "name", "list", "system", "sharepointIds", "columns"]),
  }] };
  assert.equal(actionProof(t)?.checks[0]?.sourceId, "v1.0:sites.GetLists");
  for (const change of [{ consumes: {} }, { fields: ["fields"] }, { guard: "create" },
    { args: { ...p.args, additionalProperties: true } }]) {
    assert.throws(() => actionProof({ ...t, preconditions: JSON.stringify({ ...p, ...change }) }));
  }
  assert.throws(() => actionProof({ ...t, preflights: [] }));
});

test("list titles require their own grant bound to the same item ancestry", async () => {
  const { itemSource, titlePair } = await import("./resolution-content.ts");
  const { reads } = await import("../../packages/graph/src/reads/sharepoint.ts");
  const t = reads.find(r => r.transport.id === "sharepoint.items.get")?.transport;
  assert(t);
  const primary = { ...t, transportId: t.id, kind: "selected" as const, sourceId: itemSource, reason: "Metadata only" };
  const title = { ...primary, authority: "sharepoint.items.title", transportId: "sharepoint.items.title",
    preconditions: JSON.stringify({ ...JSON.parse(t.preconditions), listTitle: true }),
    projection: JSON.stringify({ id: "listItemId", fields: { Title: { nullable: "string" } } }) };
  titlePair(primary, title);
  assert.throws(() => titlePair(primary, { ...title, preconditions: t.preconditions }));
  assert.throws(() => titlePair(primary, { ...title, authority: t.id }));
  assert.throws(() => titlePair({ ...primary, projection: title.projection }, title));
});
