import { defineChange, type ChangeContract } from "../change.ts";

const own = { source: "Outlook", target: "me", revision: "1", version: "v1.0" } as const;
const root = { ...own, method: "POST", status: 201, guard: "create", consumes: {}, ids: {} } as const;
const edit = { method: "PATCH", status: 200, guard: "reread" } as const;
const folderPath = "/me/mailFolders/{mailFolder-id}";
const folder = {
  ...own, topic: "mail.folders", version: "beta", scope: "Mail.ReadWrite",
  ids: { "mailFolder-id": "folderId" },
  consumes: { folderId: { kind: "mail.folder", from: ["mail.folders.targets", "mail.folders.childTargets"], global: true } },
  preflight: { path: folderPath, operationId: "me.GetMailFolders", documentation: "mailfolder-get", display: "displayName" },
  fields: ["displayName"],
} as const;
const categories = { topic: "mail.categories", scope: "MailboxSettings.ReadWrite" } as const;
const categoryPath = "/me/outlook/masterCategories/{outlookCategory-id}";
const notePath = "/me/notes/{note-id}";
const messagePath = "/me/messages/{message-id}";
const folderChanged = "Find the current folder in Outlook and review its name and location again.";
const categoryChanged = "Check your current Outlook categories and review the proposed change again.";

export const changes: readonly ChangeContract[] = [
  defineChange({
    ...root, op: "mail.folders.create", topic: "mail.folders", scope: "Mail.ReadWrite",
    path: "/me/mailFolders", operationId: "me.CreateMailFolders", documentation: "user-post-mailfolders",
    label: { en: "Create a mail folder", es: "Crear una carpeta de correo", ja: "メールフォルダーを作成" },
    description: "Create a visible top-level folder in your mailbox.", terms: "new folder nueva carpeta 新規 フォルダー",
    fields: ["displayName"], example: { displayName: "Travel" },
    guidance: {
      consequence: "Create a top-level folder visible to anyone with access to that part of your mailbox.",
      reconcile: "Check your top-level Outlook folders for the new name before creating another folder.",
      changed: folderChanged,
    },
  }),
  defineChange({
    ...folder, op: "mail.folders.createChild", method: "POST", status: 201, guard: "reread", parentField: "parentFolderId",
    path: folderPath + "/childFolders", operationId: "me.mailFolders.CreateChildFolders", documentation: "mailfolder-post-childfolders",
    label: { en: "Create a mail subfolder", es: "Crear una subcarpeta de correo", ja: "メールのサブフォルダーを作成" },
    description: "Create a visible subfolder under the selected mail folder.", terms: "child folder subcarpeta 子 フォルダー",
    example: { folderId: "folderId", displayName: "Receipts" },
    guidance: {
      consequence: "Create a subfolder under this folder. Anyone with access to the new folder can see its name.",
      reconcile: "Check the selected folder in Outlook for the new subfolder before creating another one.",
      changed: folderChanged,
    },
  }),
  defineChange({
    ...folder, ...edit, op: "mail.folders.rename", path: folderPath,
    operationId: "me.UpdateMailFolders", documentation: "mailfolder-update",
    label: { en: "Rename a mail folder", es: "Cambiar el nombre de una carpeta de correo", ja: "メールフォルダーの名前を変更" },
    description: "Change only the display name of one mail folder.", terms: "rename folder renombrar carpeta 名前 変更 フォルダー",
    example: { folderId: "folderId", displayName: "Travel receipts" },
    guidance: {
      consequence: "Anyone with access to the folder will see its new name. A simultaneous rename may be lost.",
      reconcile: "Check the folder name in Outlook before proposing another rename.",
      changed: folderChanged,
    },
  }),
  defineChange({
    ...root, ...categories, op: "mail.categories.create", path: "/me/outlook/masterCategories",
    operationId: "me.outlook.CreateMasterCategories", documentation: "outlookuser-post-mastercategories",
    label: { en: "Create an Outlook category", es: "Crear una categoría de Outlook", ja: "Outlook の分類項目を作成" },
    description: "Create a named category and choose its preset color.", terms: "new category nueva categoría 新規 分類",
    fields: ["displayName", "color"], example: { displayName: "Travel", color: "preset9" },
    guidance: {
      consequence: "Add this name and color to your Outlook category list. The name cannot be edited later.",
      reconcile: "Check your Outlook category list for the name and color before creating another category.",
      changed: categoryChanged,
    },
  }),
  defineChange({
    ...own, ...categories, ...edit, op: "mail.categories.recolor", path: categoryPath,
    operationId: "me.outlook.UpdateMasterCategories", documentation: "outlookcategory-update",
    label: { en: "Change an Outlook category color", es: "Cambiar el color de una categoría de Outlook", ja: "Outlook の分類色を変更" },
    description: "Change the preset color of one Outlook category.", terms: "category color categoría color 分類 色",
    fields: ["color"], example: { categoryId: "categoryId", color: "preset15" },
    ids: { "outlookCategory-id": "categoryId" }, consumes: { categoryId: { kind: "mail.category", from: ["mail.categories.get"] } },
    preflight: { path: categoryPath, operationId: "me.outlook.GetMasterCategories", documentation: "outlookcategory-get",
      scope: "MailboxSettings.Read", display: "displayName" },
    guidance: {
      consequence: "Change this category's color across Outlook. A simultaneous color change may be lost.",
      reconcile: "Check the category color in Outlook before proposing another change.",
      changed: categoryChanged,
    },
  }),
  defineChange({
    ...own, ...edit, op: "mail.notes.rename", topic: "mail.notes", scope: "ShortNotes.ReadWrite",
    path: notePath, operationId: "me.UpdateNotes", documentation: "note-update",
    label: { en: "Rename an Outlook note", es: "Cambiar el título de una nota de Outlook", ja: "Outlook メモのタイトルを変更" },
    description: "Change the title of one Outlook note.", terms: "rename note título nota メモ タイトル",
    fields: ["subject"], example: { noteId: "noteId", subject: "Travel plans" },
    ids: { "note-id": "noteId" }, consumes: { noteId: { kind: "mail.note", from: ["mail.notes.get"] } },
    preflight: { path: notePath, operationId: "me.GetNotes", documentation: "note-get", display: "subject" },
    guidance: {
      consequence: "Replace the note title. Anyone with access can see it. A simultaneous title change may be lost.",
      reconcile: "Check the note title in Outlook before proposing another rename.",
      changed: "Open the current Outlook note and review the proposed title again.",
    },
  }),
  defineChange({
    ...own, ...edit, op: "mail.messages.organize", topic: "mail.messages", scope: "Mail.ReadWrite", version: "beta",
    path: messagePath, operationId: "me.UpdateMessages", documentation: "message-update",
    label: { en: "Set message categories or flag", es: "Cambiar las categorías o la marca del mensaje", ja: "メッセージの分類やフラグを設定" },
    description: "Replace the category list or set the follow-up flag on one message. An empty list clears all categories.",
    terms: "organize categories follow-up flag clasificar categorías marca 分類 フラグ",
    fields: ["categories", "flag"], example: { messageId: "messageId", categories: ["Travel"] },
    ids: { "message-id": "messageId" }, consumes: { messageId: { kind: "mail.message", from: ["mail.messages.targets"] } },
    preflight: { path: messagePath, operationId: "me.GetMessages", documentation: "message-get", scope: "Mail.Read", display: "subject" },
    guidance: {
      consequence: "Replace the selected metadata on this message. Anyone with access may see it. A simultaneous change may be lost.",
      reconcile: "Check the categories and follow-up flag in Outlook before proposing another change.",
      changed: "Check the current message and review its categories and flag again.",
    },
  }),
];

const rulePath = "/me/mailFolders/inbox/messageRules/{messageRule-id}";
export const disableRule = defineChange({
  ...own, ...edit, op: "mail.rules.disable", topic: "mail.rules", scope: "MailboxSettings.ReadWrite",
  path: rulePath, operationId: "v1.0:api/messagerule-update.md#PATCH /me/mailFolders/inbox/messageRules/{}",
  documentation: "messagerule-update",
  label: { en: "Disable an Inbox rule", es: "Desactivar una regla de la bandeja de entrada", ja: "受信トレイのルールを無効化" },
  description: "Turn off one enabled Outlook Inbox rule. This can stop automatic filing, alerts or forwarding.",
  terms: "disable turn off inbox rule desactivar regla bandeja 受信トレイ ルール 無効",
  fields: ["isEnabled"], example: { ruleId: "ruleId", isEnabled: false },
  ids: { "messageRule-id": "ruleId" }, consumes: { ruleId: { kind: "mail.rule", from: ["mail.rules.get"] } },
  preflight: {
    path: rulePath, operationId: "v1.0:api/messagerule-get.md#GET /me/mailFolders/inbox/messageRules/{}",
    documentation: "messagerule-get", display: "displayName", scope: "MailboxSettings.Read",
  },
  guidance: {
    consequence: "Stop this Inbox rule from acting on future messages. This can interrupt filing, alerts or forwarding. Earlier actions stay in place.",
    reconcile: "Check whether this rule is off in Outlook before trying again.",
    changed: "Review the current rule in Outlook before proposing another change.",
  },
});
