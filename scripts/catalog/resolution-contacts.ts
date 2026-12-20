import assert from "node:assert/strict";
import type { ChangeTransport } from "./resolution.ts";
import type { Action } from "./resolution-actions.ts";

const folder = "/me/contactFolders/{contactFolder-id}";
const contact = "/me/contacts/{contact-id}";
const routes = new Map<string, readonly [string, string, string, string]>([
  ["people.contacts.createFolder", ["POST", "me.CreateContactFolders", "/me/contactFolders", "user-post-contactfolders"]],
  ["people.contacts.create", ["POST", "me.CreateContacts", "/me/contacts", "user-post-contacts"]],
  ["people.contacts.createChildFolder", ["POST", "me.contactFolders.CreateChildFolders", folder + "/childFolders", "contactfolder-post-childfolders"]],
  ["people.contacts.createInFolder", ["POST", "me.contactFolders.CreateContacts", folder + "/contacts", "contactfolder-post-contacts"]],
  ["people.contacts.renameFolder", ["PATCH", "me.UpdateContactFolders", folder, "contactfolder-update"]],
  ["people.contacts.update", ["PATCH", "me.UpdateContacts", contact, "contact-update"]],
  ["people.contacts.delete", ["DELETE", "me.DeleteContacts", contact, "contact-delete"]],
]);

export function contactProof(t: ChangeTransport): Action {
  const route = routes.get(t.id);
  assert(route && t.id === t.authority && t.scope === "Contacts.ReadWrite" && t.target === "me" && t.effect === "write" &&
    t.paging === "single", "unreviewed contacts authority");
  assert.deepEqual([t.method, t.operationId, t.path, t.documentation], route);
  const custom = t.path.startsWith(folder);
  const version = custom ? "beta" : "v1.0";
  const create = t.method === "POST";
  const remove = t.method === "DELETE";
  const direct = create && !custom;
  const parent = create && custom;
  const fields = remove ? [] : create && t.path.endsWith("/contacts") ? ["givenName", "surname"] : ["displayName"];
  const p = JSON.parse(t.preconditions);
  assert(t.version === version && p.guard === (direct ? "create" : remove ? "etag" : "reread") &&
    p.status === (create ? 201 : remove ? 204 : 200) && p.fixed === undefined && p.args.additionalProperties === false &&
    p.parentField === (parent ? "parentFolderId" : undefined) && t.preflights.length === (direct ? 0 : 1),
  "unverified contacts action");
  const ref = custom ? "folderId" : "contactId";
  const required = direct ? fields : [ref, ...fields];
  assert.deepEqual(p.args.required, required);
  assert.deepEqual(Object.keys(p.args.properties).sort(), required.toSorted());
  assert.deepEqual(p.fields, fields);
  assert.deepEqual(p.ids, direct ? {} : { [custom ? "contactFolder-id" : "contact-id"]: ref });
  assert.deepEqual(p.consumes, direct ? {} : custom
    ? { folderId: { kind: "people.folder", from: ["people.contacts.folders"] } }
    : { contactId: { kind: "people.contact", from: ["people.contacts.list"] } });
  assert.deepEqual(JSON.parse(t.projection), remove ? {} : { id: "id", ...(parent && { parentFolderId: "id" }),
    ...Object.fromEntries(fields.map(field => [field, "string"])) });
  const checks = [];
  if (!direct) {
    const get = t.preflights[0];
    assert(get && get.path === (custom ? folder : contact) && get.version === version && get.scope === "Contacts.Read");
    assert.deepEqual(JSON.parse(get.preconditions), { args: { [ref]: "id" }, ids: p.ids, consumes: p.consumes,
      ...(custom && { customContactFolder: true }) });
    assert.deepEqual(JSON.parse(get.projection), { id: "id", displayName: "string" });
    checks.push({ sourceId: custom ? "beta:me.GetContactFolders" : "v1.0:me.GetContacts", scope: "Contacts.Read",
      documentation: custom ? "contactfolder-get" : "contact-get" });
  }
  return { topic: "People", sourceId: version + ":" + t.operationId, effect: create ? "create" : remove ? "delete" : "update", checks };
}
