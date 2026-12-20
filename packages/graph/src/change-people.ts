import { z } from "zod";
import type { ChangeSpec } from "./change.ts";
import { GraphError } from "./mail.ts";

// Names appear literally at approval. Disallow invisible changes, controls and blank names.
export const contactName = z.string().min(1).max(128).refine(value =>
  value === value.trim() && /[\p{L}\p{N}]/u.test(value) &&
  !/[\p{Cc}\p{Cs}\p{Zl}\p{Zp}\p{Default_Ignorable_Code_Point}]/u.test(value));

const folders = "/me/contactFolders";
const contacts = "/me/contacts";
const folder = folders + "/{contactFolder-id}";
const contact = contacts + "/{contact-id}";

function requireContact(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("unavailable");
}

// Personal Outlook records only. Never let the shared or directory selectors use this compiler.
export function checkPeople(spec: ChangeSpec) {
  const { method, operationId, path, fields, guard, status, ids, consumes, preflight } = spec;
  const matches = (name: string, id: string, route: string, doc: string, keys: string) =>
    spec.op === "people.contacts." + name && operationId === id && path === route &&
    spec.documentation === doc && fields.join(",") === keys;
  requireContact(spec.scope === "Contacts.ReadWrite" && spec.target === "me" &&
    spec.topic === "people.contacts" && !("complete" in spec));
  if (guard === "create") {
    requireContact(spec.version === "v1.0" && method === "POST" && status === 201 &&
      !preflight && !Object.keys(ids).length && !Object.keys(consumes).length && !("parentField" in spec));
    requireContact(matches("createFolder", "me.CreateContactFolders", folders, "user-post-contactfolders", "displayName") ||
      matches("create", "me.CreateContacts", contacts, "user-post-contacts", "givenName,surname"));
    return;
  }
  const custom = preflight.path === folder;
  const key = custom ? "folderId" : "contactId";
  const issuer = consumes[key];
  requireContact(preflight.scope === "Contacts.Read" && preflight.display === "displayName" && !preflight.skipSelect &&
    Object.keys(ids).length === 1 && Object.keys(consumes).length === 1 &&
    ids[custom ? "contactFolder-id" : "contact-id"] === key && issuer && !issuer.global && !issuer.parents?.length &&
    issuer.kind === (custom ? "people.folder" : "people.contact") && issuer.from.length === 1 &&
    issuer.from[0] === (custom ? "people.contacts.folders" : "people.contacts.list"));
  if (custom) {
    requireContact(spec.version === "beta" && preflight.operationId === "me.GetContactFolders" &&
      preflight.documentation === "contactfolder-get" && guard === "reread");
    if (method === "POST") {
      requireContact(status === 201 && spec.parentField === "parentFolderId" &&
        (matches("createChildFolder", "me.contactFolders.CreateChildFolders", folder + "/childFolders",
          "contactfolder-post-childfolders", "displayName") ||
        matches("createInFolder", "me.contactFolders.CreateContacts", folder + "/contacts",
          "contactfolder-post-contacts", "givenName,surname")));
      return;
    }
    requireContact(method === "PATCH" && status === 200 && !("parentField" in spec) &&
      matches("renameFolder", "me.UpdateContactFolders", folder, "contactfolder-update", "displayName"));
    return;
  }
  requireContact(spec.version === "v1.0" && preflight.path === contact && preflight.operationId === "me.GetContacts" &&
    preflight.documentation === "contact-get" && !("parentField" in spec));
  requireContact(method === "PATCH" && guard === "reread" && status === 200 &&
    matches("update", "me.UpdateContacts", contact, "contact-update", "displayName") ||
    method === "DELETE" && guard === "etag" && status === 204 &&
    matches("delete", "me.DeleteContacts", contact, "contact-delete", ""));
}
