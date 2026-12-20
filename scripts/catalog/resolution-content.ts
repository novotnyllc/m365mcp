import assert from "node:assert/strict";
import type { ChangeTransport, Resolution, SiblingProof } from "./resolution.ts";
import type { Action } from "./resolution-actions.ts";

const appendPage = "v1.0:api/page-update.md#PATCH /me/onenote/pages/{}/content";

const containers = new Map([
  ["onenote.createNotebook", ["me.onenote.CreateNotebooks", "onenote-post-notebooks"]],
  ["onenote.createSection", ["me.onenote.notebooks.CreateSections", "notebook-post-sections"]],
  ["onenote.createSectionGroup", ["me.onenote.notebooks.CreateSectionGroups", "notebook-post-sectiongroups"]],
]);

export function pageProof(t: ChangeTransport): Action {
  const p = JSON.parse(t.preconditions);
  const container = containers.get(t.id);
  if (container) {
    const root = t.id === "onenote.createNotebook";
    assert(t.version === "v1.0" && t.target === "me" && t.method === "POST" && t.effect === "write" &&
      t.scope === "Notes.Create" && t.operationId === container[0] && t.documentation === container[1] &&
      t.id === "onenote." + p.notesAction && p.status === 201 && p.encoding === "application/json" &&
      p.guard === (root ? "create" : "reread") && p.fixed === undefined, "invalid OneNote container creation");
    assert.deepEqual(p.fields, ["displayName"]);
    assert.deepEqual(p.ids, root ? {} : { "notebook-id": "notebookId" });
    assert.deepEqual(p.consumes, root ? {} : { notebookId: { kind: "onenote.notebook", from: ["onenote.notebooks"] } });
    assert.deepEqual(p.requiresRights, root ? [] : ["onenote.notebooks"]);
    assert.deepEqual(JSON.parse(t.projection), { id: "id", displayName: "string", ...(root && { userRole: "Owner", isShared: false }) });
    const checks = [];
    assert.equal(t.preflights.length, root ? 0 : 1);
    if (!root) {
      const [lookup] = t.preflights;
      const fields = ["id", "displayName", "lastModifiedDateTime", "userRole", "isShared"];
      assert(lookup && lookup.path === "/me/onenote/notebooks/{notebook-id}", "missing notebook parent");
      assert.deepEqual(JSON.parse(lookup.projection), { fields });
      assert.deepEqual(JSON.parse(lookup.preconditions), { ids: p.ids, select: fields.join(","), userRole: "Owner", consumes: p.consumes });
      checks.push({ scope: t.scope, sourceId: "v1.0:me.onenote.GetNotebooks", documentation: "notebook-get" });
    }
    return { sourceId: "v1.0:" + t.operationId, topic: "OneNote", effect: "create", checks };
  }
  const append = t.id === "onenote.appendPage";
  const operation = append ? appendPage : "me.onenote.sections.CreatePages";
  assert((append || t.id === "onenote.createPage") && t.version === "v1.0" && t.target === "me" &&
    t.effect === "write" && p.guard === "reread" && t.id === "onenote." + p.notesAction &&
    t.method === (append ? "PATCH" : "POST") && t.operationId === operation && p.status === (append ? 204 : 201) &&
    p.encoding === (append ? "application/json" : "text/html") && t.scope === (append ? "Notes.ReadWrite" : "Notes.Create") &&
    t.documentation === (append ? "page-update" : "section-post-pages"), "invalid page change");
  assert.deepEqual(p.ids, append ? { "onenotePage-id": "pageId" } : { "onenoteSection-id": "sectionId" });
  assert.deepEqual(p.consumes, {
    notebookId: { kind: "onenote.notebook", from: ["onenote.notebooks"] },
    sectionId: { kind: "onenote.section", from: ["onenote.notebookSections"], parents: ["notebookId"] },
    ...(append && { pageId: { kind: "onenote.page", from: ["onenote.pages"], parents: ["sectionId"] } }),
  });
  assert.deepEqual(p.requiresRights, ["onenote.notebooks", "onenote.notebookSections", ...(append ? ["onenote.pages"] : [])]);
  assert.deepEqual(p.fields, append ? ["text"] : ["title", "text"]);
  assert.deepEqual(p.fixed, append ? { action: "append", target: "body" } : undefined);
  assert.deepEqual(JSON.parse(t.projection), append ? {} : { id: "id", title: "string" });
  const [get] = t.preflights;
  assert(get && get.scope === t.scope, "missing notebook lookup");
  const fields = ["id", append ? "title" : "displayName", "lastModifiedDateTime"];
  assert.deepEqual(JSON.parse(get.preconditions), { ids: p.ids, select: fields.join(","), userRole: "Owner",
    expand: append ? "parentNotebook,parentSection" : "parentNotebook", consumes: p.consumes });
  assert.deepEqual(JSON.parse(get.projection), { fields, parentNotebook: ["id", "displayName", "isShared", "userRole"],
    ...(append && { parentSection: ["id", "displayName"] }) });
  return { sourceId: append ? appendPage : "v1.0:" + operation, topic: "OneNote", effect: append ? "update content" : "create",
    checks: [{ scope: t.scope, sourceId: append ? "v1.0:me.onenote.GetPages" : "v1.0:me.onenote.GetSections",
      documentation: append ? "page-get" : "onenotesection-get" }] };
}

export function titleProof(t: ChangeTransport): Action {
  const p = JSON.parse(t.preconditions);
  const [list, item] = t.preflights;
  const create = t.id === "sharepoint.items.create";
  const parent = "/sites/{site-id}/lists/{list-id}";
  assert(list && list.path === parent && t.authority === t.id && t.version === "v1.0" && t.target === "sites" &&
    t.effect === "write" && t.scope === "Sites.ReadWrite.All", "invalid list item title authority");
  assert.deepEqual(p.ids, { "site-id": "siteId", "list-id": "listId", ...(!create && { "listItem-id": "itemId" }) });
  assert.deepEqual(p.consumes, {
    siteId: { kind: "sharepoint.site", from: ["sharepoint.sites.followed", "sharepoint.sites.root", "sharepoint.sites.get"] },
    listId: { kind: "sharepoint.lists.list", from: ["sharepoint.lists.list"], parents: ["siteId"] },
    ...(!create && { itemId: { kind: "sharepoint.items.list", from: ["sharepoint.items.list"], parents: ["siteId", "listId"] } }),
  });
  assert.deepEqual(JSON.parse(list.preconditions), { guard: "genericList", select: "id,name,list,system,sharepointIds",
    expand: "columns(select=id,name,displayName,readOnly,hidden,text)" });
  assert.deepEqual(JSON.parse(list.projection), ["id", "name", "list", "system", "sharepointIds", "columns"]);
  const checks = [{ scope: t.scope, sourceId: "v1.0:sites.GetLists", documentation: "list-get" }];
  if (create) {
    assert(!item && t.method === "POST" && t.operationId === "sites.lists.CreateItems" && t.path === parent + "/items" &&
      t.documentation === "listitem-create" && p.guard === "reread" && p.status === 201 &&
      p.args.additionalProperties === false, "invalid list item creation");
    assert.deepEqual(p.args.required, ["siteId", "listId", "title"]);
    assert.deepEqual(Object.keys(p.args.properties).sort(), ["listId", "siteId", "title"]);
    assert.deepEqual(p.fields, ["fields.Title"]);
    assert.deepEqual(JSON.parse(t.projection), { id: "listItemId" });
  } else {
    assert(item && t.id === "sharepoint.items.rename" && t.method === "PATCH" && t.operationId === "sites.lists.items.UpdateFields" &&
      t.documentation === "listitem-update" && p.guard === "etag" && p.status === 200, "invalid list item title update");
    assert.deepEqual(p.fields, ["Title"]);
    assert.deepEqual(JSON.parse(t.projection), { Title: "string" });
    assert.deepEqual(JSON.parse(item.preconditions), { guard: "etag", select: "id,eTag,sharepointIds", expand: "fields(select=Title)" });
    assert.deepEqual(JSON.parse(item.projection), ["id", "eTag", "sharepointIds", "fields"]);
    checks.push({ scope: t.scope, sourceId: "v1.0:sites.lists.GetItems", documentation: "listitem-get" });
  }
  return { topic: "SharePoint", sourceId: "v1.0:" + t.operationId, effect: create ? "create" : "update", checks };
}

export const itemSource = "v1.0:sites.lists.GetItems";
export function titlePair(first: Exclude<Resolution, { kind: "excluded" }>, second: SiblingProof) {
  assert(first.transportId === "sharepoint.items.get" && second.transportId === "sharepoint.items.title" &&
    [first, second].every(t => t.kind === "selected" && t.sourceId === itemSource && t.version === "v1.0" &&
      t.method === "GET" && t.documentation === "listitem-get" && t.authority === t.transportId &&
      t.scope === "Sites.Read.All" && t.paging === "single" && t.target === "sites" &&
      t.path === "/sites/{site-id}/lists/{list-id}/items/{listItem-id}"), "unverified list item title sibling");
  const p = JSON.parse(first.preconditions);
  assert.deepEqual(p.ids, { "site-id": "siteId", "list-id": "listId", "listItem-id": "itemId" });
  assert.deepEqual(p.consumes, {
    siteId: { kind: "sharepoint.site", from: ["sharepoint.sites.followed", "sharepoint.sites.root", "sharepoint.sites.get"] },
    listId: { kind: "sharepoint.lists.list", from: ["sharepoint.lists.list"], parents: ["siteId"] },
    itemId: { kind: "sharepoint.items.list", from: ["sharepoint.items.list"], parents: ["siteId", "listId"] },
  });
  assert(!p.listTitle && !("fields" in JSON.parse(first.projection)), "title must be separately granted");
  assert.deepEqual(JSON.parse(second.preconditions), { ...p, listTitle: true });
  assert.deepEqual(JSON.parse(second.projection), { id: "listItemId", fields: { Title: { nullable: "string" } } });
}
