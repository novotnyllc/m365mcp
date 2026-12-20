import { defineChange, type ChangeContract } from "../change.ts";

const own = { source: "Outlook", topic: "people.contacts", scope: "Contacts.ReadWrite", revision: "1", target: "me" } as const;
const root = {
  ...own, version: "v1.0", method: "POST", guard: "create", status: 201, ids: {}, consumes: {},
} as const;
const folder = {
  ...own, version: "beta", ids: { "contactFolder-id": "folderId" },
  consumes: { folderId: { kind: "people.folder", from: ["people.contacts.folders"] } },
  preflight: { path: "/me/contactFolders/{contactFolder-id}", operationId: "me.GetContactFolders",
    documentation: "contactfolder-get", display: "displayName", scope: "Contacts.Read" },
} as const;
const child = { ...folder, method: "POST", status: 201, guard: "reread", parentField: "parentFolderId" } as const;
const contact = {
  ...own, version: "v1.0", ids: { "contact-id": "contactId" },
  consumes: { contactId: { kind: "people.contact", from: ["people.contacts.list"] } },
  preflight: { path: "/me/contacts/{contact-id}", operationId: "me.GetContacts",
    documentation: "contact-get", display: "displayName", scope: "Contacts.Read" },
} as const;
const rename = { method: "PATCH", status: 200, guard: "reread", fields: ["displayName"] } as const;
const newName = { givenName: "Alex", surname: "Example" };
const folderChanged = "Check the folder name and location in Outlook and review a new proposal.";
const contactChanged = "Check the current contact in Outlook and review a new proposal.";
const visibility = " Anyone with access to the folder may see the name. No message or invitation is sent.";

export const changes: readonly ChangeContract[] = [
  defineChange({
    ...root, op: "people.contacts.createFolder", operationId: "me.CreateContactFolders",
    path: "/me/contactFolders", documentation: "user-post-contactfolders",
    label: { en: "Create a contact folder", es: "Crear una carpeta de contactos", ja: "連絡先フォルダーを作成" },
    description: "Create a top-level Outlook contact folder in your mailbox.",
    terms: "new contact folder nueva carpeta contactos 新規 連絡先 フォルダー",
    fields: ["displayName"], example: { displayName: "Suppliers" },
    guidance: {
      consequence: "Add a top-level contact folder. Anyone with access may see its name. This grants no new access.",
      reconcile: "Check your Outlook contact folders for this name before creating another folder.", changed: folderChanged,
    },
  }),
  defineChange({
    ...root, op: "people.contacts.create", operationId: "me.CreateContacts", path: "/me/contacts",
    documentation: "user-post-contacts", fields: ["givenName", "surname"], example: newName,
    label: { en: "Create a contact by name", es: "Crear un contacto por nombre", ja: "氏名で連絡先を作成" },
    description: "Save a name in your default Outlook contacts folder.",
    terms: "add person address book agregar contacto libreta 連絡先 追加 氏名",
    guidance: {
      consequence: "Save the given name and surname in your default Outlook contacts folder." + visibility,
      reconcile: "Look for this name in your default Outlook contacts folder before creating another record.",
      changed: contactChanged,
    },
  }),
  defineChange({
    ...child, op: "people.contacts.createChildFolder", operationId: "me.contactFolders.CreateChildFolders",
    path: folder.preflight.path + "/childFolders", documentation: "contactfolder-post-childfolders",
    fields: ["displayName"], example: { folderId: "folderA=", displayName: "Local" },
    label: { en: "Create a contact subfolder", es: "Crear una subcarpeta de contactos", ja: "連絡先のサブフォルダーを作成" },
    description: "Add a subfolder to one of your custom contact folders.",
    terms: "new contact subfolder nueva subcarpeta contactos 新規 連絡先 サブフォルダー",
    guidance: {
      consequence: "Create a contact subfolder under this folder. Anyone with access may see the new name.",
      reconcile: "Check this contact folder for the new subfolder before creating another one.", changed: folderChanged,
    },
  }),
  defineChange({
    ...child, op: "people.contacts.createInFolder", operationId: "me.contactFolders.CreateContacts",
    path: folder.preflight.path + "/contacts", documentation: "contactfolder-post-contacts",
    fields: ["givenName", "surname"], example: { folderId: "folderA=", ...newName },
    label: { en: "Create a contact in a custom folder", es: "Crear un contacto en una carpeta personalizada",
      ja: "カスタムフォルダーに連絡先を作成" },
    description: "Save a name in a selected custom contact folder.",
    terms: "add contact in folder agregar contacto en carpeta フォルダー 連絡先 追加",
    guidance: {
      consequence: "Save the given name and surname in the selected custom Outlook contact folder." + visibility,
      reconcile: "Look for this name in the selected Outlook contact folder before adding it again.",
      changed: folderChanged,
    },
  }),
  defineChange({
    ...folder, ...rename, op: "people.contacts.renameFolder", operationId: "me.UpdateContactFolders",
    path: folder.preflight.path, documentation: "contactfolder-update", example: { folderId: "folderA=", displayName: "Partners" },
    label: { en: "Rename a custom contact folder", es: "Cambiar el nombre de una carpeta de contactos",
      ja: "カスタム連絡先フォルダーの名前を変更" },
    description: "Replace the name of one custom Outlook contact folder.",
    terms: "rename contact folder renombrar carpeta contactos 連絡先 フォルダー 改名",
    guidance: {
      consequence: "Anyone with access may see this folder’s new name. A simultaneous rename may be lost.",
      reconcile: "Check the contact folder name in Outlook before proposing another rename.", changed: folderChanged,
    },
  }),
  defineChange({
    ...contact, ...rename, op: "people.contacts.update", operationId: "me.UpdateContacts",
    path: contact.preflight.path, documentation: "contact-update", example: { contactId: "contactA=", displayName: "Alex Example" },
    label: { en: "Rename a contact", es: "Cambiar el nombre visible de un contacto", ja: "連絡先の表示名を変更" },
    description: "Change only the display name of one contact in your default folder.",
    terms: "rename contact edit display name modificar nombre contacto 連絡先 表示名 変更",
    guidance: {
      consequence: "Replace the visible name in your contacts. Anyone with access may see it. A simultaneous name change may be lost.",
      reconcile: "Check the display name in Outlook before proposing another change.", changed: contactChanged,
    },
  }),
  defineChange({
    ...contact, op: "people.contacts.delete", operationId: "me.DeleteContacts", method: "DELETE",
    path: contact.preflight.path, documentation: "contact-delete", status: 204, guard: "etag",
    fields: [], example: { contactId: "contactA=" },
    label: { en: "Delete a contact", es: "Eliminar un contacto", ja: "連絡先を削除" },
    description: "Delete one contact from your default Outlook contacts folder.",
    terms: "delete remove contact borrar eliminar contacto 連絡先 削除",
    guidance: {
      consequence: "Remove this contact and its saved details. Others may lose access. If Outlook ignores the version check, a later edit could be lost.",
      reconcile: "Check the default contacts folder and Deleted Items in Outlook before proposing another deletion.",
      changed: contactChanged,
    },
  }),
];
