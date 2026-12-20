import type { ReadSpec } from "./contracts.ts";
import { contactsDeltaSpecs } from "./contacts-delta.ts";

const root = "/users/{user-id}";
const folders = root + "/contactFolders";
const folder = folders + "/{contactFolder-id}";
const child = folder + "/childFolders/{contactFolder-id1}";
const myChild = "/me/contactFolders/{contactFolder-id}/childFolders/{contactFolder-id1}/contacts";
const lower = root + "/contactfolders/{contactFolder-id}/contacts";
const item = "/{contact-id}";
const own = {
  method: "GET", version: "v1.0", scope: "Contacts.Read", revision: "1", topic: "people.contacts",
  paging: "page", effect: "read", target: "me",
} as const;
const personal = { ...own, ownPeople: true, target: "users" } as const;
const text = { nullable: "string" } as const;
const named = { id: "id", displayName: text } as const;
const changed = { ...named, lastModifiedDateTime: text } as const;
const work = { ...named, companyName: text, jobTitle: text, department: text } as const;
const categories = { displayName: text, categories: ["string"] } as const;
const photo = {
  documentation: "profilephoto-get", paging: "single", fields: { width: { nullable: "number" }, height: { nullable: "number" } },
} as const;
const image = { ...photo, binary: "photo", fields: { base64: "string", mediaType: "string" } } as const;
const inFolder = {
  args: { folderId: "id" }, ids: { "contactFolder-id": "folderId" },
  consumes: { folderId: { kind: "people.folder", from: ["people.contacts.folders"] } },
} as const;
const inChild = {
  args: { ...inFolder.args, childId: "id" }, ids: { ...inFolder.ids, "contactFolder-id1": "childId" },
  consumes: { ...inFolder.consumes, childId: {
    kind: "people.personal.child", from: ["people.personal.children"], parents: ["folderId"],
  } },
} as const;
const contact = {
  args: { contactId: "id" }, ids: { "contact-id": "contactId" }, paging: "single",
  consumes: { contactId: { kind: "people.personal.contact", from: ["people.personal.contacts"] } },
} as const;
const folderContact = {
  args: { ...inFolder.args, ...contact.args }, ids: { ...inFolder.ids, ...contact.ids }, paging: "single",
  consumes: { ...inFolder.consumes, contactId: {
    kind: "people.personal.folderContact", from: ["people.personal.inFolder"], parents: ["folderId"],
  } },
} as const;
const lists = { ...personal, topic: "people.lists" } as const;
const lowerPhoto = "v1.0:api/profilephoto-get.md#GET /users/{}/contactfolders/{}/contacts/{}/photo";

// A folder-name lookup cannot authorize reading its contents. Only the separate
// custom-folder selector checks wellKnownName and issues people.folder.
const specs = [
  { ...own, op: "people.contacts.folderNames", operationId: "me.ListContactFolders", path: "/me/contactFolders",
    documentation: "user-list-contactfolders", fields: { displayName: text } },
  { ...own, ...inFolder, op: "people.contacts.folderName", operationId: "me.GetContactFolders", paging: "single",
    path: "/me/contactFolders/{contactFolder-id}", documentation: "contactfolder-get", fields: named },
  { ...own, ...inFolder, op: "people.contacts.categories", documentation: "user-list-contacts",
    operationId: "v1.0:api/user-list-contacts.md#GET /me/contactfolders/{}/contacts",
    path: "/me/contactfolders/{contactFolder-id}/contacts", fields: categories, matchArgs: { parentFolderId: "folderId" } },
  { ...personal, op: "people.personal.folders", operationId: "users.ListContactFolders", path: folders,
    documentation: "user-list-contactfolders", fields: named, produces: { field: "id", kind: "people.personal.folderName" } },
  { ...personal, op: "people.personal.folder", operationId: "users.GetContactFolders", path: folder, paging: "single",
    documentation: "contactfolder-get", fields: named, args: inFolder.args, ids: inFolder.ids,
    consumes: { folderId: { kind: "people.personal.folderName", from: ["people.personal.folders"] } } },
  { ...personal, op: "people.personal.contacts", operationId: "users.ListContacts", path: root + "/contacts",
    documentation: "contactfolder-list-contacts", fields: changed, produces: { field: "id", kind: "people.personal.contact" } },
  { ...personal, ...contact, op: "people.personal.contact", operationId: "users.GetContacts", path: root + "/contacts" + item,
    documentation: "contact-get", fields: work },
  { ...personal, ...contact, ...photo, op: "people.personal.photo", operationId: "users.contacts.GetPhoto",
    path: root + "/contacts" + item + "/photo" },
  { ...personal, ...contact, ...image, op: "people.personal.image", operationId: "users.contacts.GetPhotoContent",
    path: root + "/contacts" + item + "/photo/$value" },
  { ...personal, ...inFolder, op: "people.personal.inFolder", operationId: "users.contactFolders.ListContacts",
    documentation: "contactfolder-list-contacts", path: folder + "/contacts", matchArgs: { parentFolderId: "folderId" },
    fields: changed, produces: { field: "id", kind: "people.personal.folderContact" } },
  { ...personal, ...inFolder, op: "people.personal.roles", path: lower, documentation: "user-list-contacts",
    operationId: "v1.0:api/user-list-contacts.md#GET /users/{}/contactfolders/{}/contacts",
    fields: { displayName: text, jobTitle: text }, matchArgs: { parentFolderId: "folderId" } },
  { ...personal, ...folderContact, op: "people.personal.folderContact", path: lower + item, documentation: "contact-get",
    operationId: "v1.0:api/contact-get.md#GET /users/{}/contactfolders/{}/contacts/{}",
    fields: work, matchArgs: { parentFolderId: "folderId" } },
  { ...personal, ...folderContact, ...photo, op: "people.personal.folderPhoto", operationId: lowerPhoto,
    path: lower + item + "/photo" },
  { ...personal, ...folderContact, ...image, op: "people.personal.folderImage", operationId: lowerPhoto + "/$value",
    path: lower + item + "/photo/$value" },
  { ...personal, ...inFolder, op: "people.personal.children", operationId: "users.contactFolders.ListChildFolders",
    documentation: "contactfolder-list-childfolders", path: folder + "/childFolders", fields: named,
    matchArgs: { parentFolderId: "folderId" }, produces: { field: "id", kind: "people.personal.child" } },
  { ...personal, ...inChild, op: "people.personal.childContacts", operationId: "users.contactFolders.childFolders.ListContacts",
    documentation: "user-list-contacts", path: child + "/contacts", fields: changed,
    matchArgs: { parentFolderId: "childId" }, produces: { field: "id", kind: "people.personal.childContact" } },
  { ...personal, op: "people.personal.childContact", operationId: "users.contactFolders.childFolders.GetContacts",
    documentation: "contact-get", path: child + "/contacts" + item, fields: work, paging: "single",
    args: { ...inChild.args, ...contact.args }, ids: { ...inChild.ids, ...contact.ids },
    matchArgs: { parentFolderId: "childId" }, consumes: { ...inChild.consumes, contactId: {
      kind: "people.personal.childContact", from: ["people.personal.childContacts"], parents: ["folderId", "childId"],
    } } },
  { ...own, ...inChild, op: "people.contacts.childCompanies", operationId: "me.contactFolders.childFolders.ListContacts",
    documentation: "user-list-contacts", path: myChild, fields: { ...named, companyName: text },
    matchArgs: { parentFolderId: "childId" }, produces: { field: "id", kind: "people.personal.childCompany" } },
  { ...own, op: "people.contacts.childCategories", operationId: "me.contactFolders.childFolders.GetContacts",
    documentation: "contact-get", path: myChild + item, fields: { ...named, categories: ["string"] }, paging: "single",
    args: { ...inChild.args, ...contact.args }, ids: { ...inChild.ids, ...contact.ids },
    matchArgs: { parentFolderId: "childId" }, consumes: { ...inChild.consumes, contactId: {
      kind: "people.personal.childCompany", from: ["people.contacts.childCompanies"], parents: ["folderId", "childId"],
    } } },
  { ...lists, op: "people.personal.lists", operationId: "users.ListDistributionLists", path: root + "/distributionLists",
    documentation: "user-list-distributionlists", fields: changed, produces: { field: "id", kind: "people.personal.list" } },
  { ...lists, op: "people.personal.list", operationId: "users.GetDistributionLists", paging: "single",
    path: root + "/distributionLists/{distributionList-id}", documentation: "distributionlist-get",
    args: { listId: "id" }, ids: { "distributionList-id": "listId" }, fields: { ...named, categories: ["string"] },
    consumes: { listId: { kind: "people.personal.list", from: ["people.personal.lists"] } } },
  { ...personal, op: "people.personal.suggestions", operationId: "users.ListPeople", path: root + "/people",
    scope: "People.Read", topic: "people.suggestions", documentation: "user-list-people", fields: { displayName: text, companyName: text } },
  ...contactsDeltaSpecs(),
] as const;

export function personalPeopleSpecs() { return structuredClone(specs); }

// Match the entire contract before the compiler may substitute the caller's
// authenticated object ID. No argument or sealed member can fill that slot.
export function validatePersonalPeople(spec: ReadSpec) {
  const expected = specs.find(item => item.op === spec.op);
  if (!expected && !("ownPeople" in spec) && !spec.op.startsWith("people.personal.") &&
      !/^\/users\/[^/]+\/(?:people|distributionLists)(?:\/|$)/i.test(spec.path) &&
      ![spec.produces, ...Object.values(spec.consumes ?? {})].some(rule => rule?.kind.startsWith("people.personal."))) return;
  const { label: _label, example: _example, terms: _terms, description: _description, source: _source, ...wire } = spec;
  if (!expected || Object.keys(wire).length !== Object.keys(expected).length ||
      !Object.entries(expected).every(([key, value]) => JSON.stringify(Reflect.get(wire, key)) === JSON.stringify(value))) {
    throw new Error("Invalid personal People contract");
  }
}
