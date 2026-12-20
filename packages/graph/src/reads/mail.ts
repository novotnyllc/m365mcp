import { defineRead, type ReadContract } from "../contracts.ts";

const own = { source: "Outlook", target: "me", method: "GET", effect: "read", version: "v1.0", revision: "1" } as const;
const settings = { ...own, scope: "MailboxSettings.Read" } as const;
const preference = {
  ...settings, topic: "mail.settings", documentation: "user-get-mailboxsettings", paging: "single", example: {}, skipSelect: true,
} as const;
const instant = { nullable: { dateTime: "string", timeZone: "string" } } as const;
const notes = { ...own, scope: "ShortNotes.Read", topic: "mail.notes" } as const;
const text = { nullable: "string" } as const;
const flag = { nullable: "boolean" } as const;
const count = { nullable: "number" } as const;
const category = { id: "id", displayName: text, color: text } as const;
const rule = { id: "id", displayName: text, sequence: count, isEnabled: flag } as const;
const attachment = { id: "id", name: text, contentType: text, size: "number", isInline: "boolean" } as const;
const folder = {
  args: { folderId: "id" }, ids: { "mailFolder-id": "folderId" }, example: { folderId: "folderId" },
  consumes: { folderId: { kind: "mail.folder", from: ["mail.folders.targets", "mail.folders.childTargets"], global: true } },
} as const;
const message = {
  args: { messageId: "id" }, ids: { "message-id": "messageId" }, example: { messageId: "messageId" },
  consumes: { messageId: { kind: "mail.message", from: ["mail.messages.targets"] } },
} as const;
// A folder detail reference keeps the root/child issuer chain while identifying the
// folder itself. Every folder message is bound to this same resolved folder ID.
const verifiedFolder = { ...folder, consumes: { folderId: { kind: "mail.folder", from: ["mail.folders.get"] } } } as const;
const inFolder = {
  args: { ...folder.args, ...message.args }, ids: { ...folder.ids, ...message.ids },
  example: { ...folder.example, ...message.example },
  consumes: {
    ...verifiedFolder.consumes,
    messageId: { kind: "mail.folderMessage", from: ["mail.folders.messages"], parents: ["folderId"] },
  },
} as const;
const location = {
  ...own, scope: "Mail.ReadBasic", version: "beta", paging: "page", topic: "mail.folders",
  produces: { field: "id", kind: "mail.folder" }, fields: { id: "id", displayName: "string", wellKnownName: text },
} as const;
const note = {
  args: { noteId: "id" }, ids: { "note-id": "noteId" }, example: { noteId: "noteId" },
  consumes: { noteId: { kind: "mail.note", from: ["mail.notes.list"] } },
} as const;

export const reads: readonly ReadContract[] = [
  defineRead({
    ...notes, op: "mail.notes.list", path: "/me/notes", operationId: "me.ListNotes", documentation: "user-list-notes",
    revision: "2", produces: { field: "id", kind: "mail.note" },
    label: { en: "List Outlook notes", es: "Ver notas de Outlook", ja: "Outlook のメモ一覧" },
    terms: "notes sticky notas adhesivas メモ 付箋", description: "List your Outlook note titles and modification times.",
    paging: "page", example: { limit: 5 }, fields: { id: "id", subject: text, lastModifiedDateTime: text },
  }),
  defineRead({
    ...notes, ...note, op: "mail.notes.get", revision: "3",
    produces: { field: "id", kind: "mail.note" }, path: "/me/notes/{note-id}", operationId: "me.GetNotes", documentation: "note-get",
    label: { en: "Read Outlook note details", es: "Ver detalles de una nota de Outlook", ja: "Outlook メモの詳細を表示" },
    terms: "note details nota detalles メモ 詳細", description: "Read a note title, dates, categories and attachment status with a temporary reference for review.",
    paging: "single", fields: {
      id: "id", subject: text, createdDateTime: text, lastModifiedDateTime: text, categories: ["string"], hasAttachments: flag,
    },
  }),
  defineRead({
    ...notes, ...note, op: "mail.notes.attachments", path: "/me/notes/{note-id}/attachments",
    revision: "2", produces: { field: "id", kind: "mail.attachment" },
    operationId: "me.notes.ListAttachments", documentation: "note-list-attachments",
    label: { en: "List Outlook note attachments", es: "Ver adjuntos de una nota de Outlook", ja: "Outlook メモの添付一覧" },
    terms: "notes attachments notas adjuntos メモ 添付", description: "List attachment names, types, sizes and inline status for one Outlook note.",
    paging: "page", skipTop: true, fields: attachment,
  }),
  defineRead({
    ...settings, op: "mail.categories.list", topic: "mail.categories", path: "/me/outlook/masterCategories",
    revision: "2", produces: { field: "id", kind: "mail.category" },
    operationId: "me.outlook.ListMasterCategories", documentation: "outlookuser-list-mastercategories",
    label: { en: "List Outlook categories", es: "Ver categorías de Outlook", ja: "Outlook の分類項目一覧" },
    terms: "categories colors categorías colores 分類 色", description: "List your Outlook master category names and color codes.",
    paging: "page", fields: category, example: { limit: 5 },
  }),
  defineRead({
    ...settings, op: "mail.categories.get", revision: "3", topic: "mail.categories",
    consumes: { categoryId: { kind: "mail.category", from: ["mail.categories.list"] } },
    produces: { field: "id", kind: "mail.category" }, path: "/me/outlook/masterCategories/{outlookCategory-id}",
    operationId: "me.outlook.GetMasterCategories", documentation: "outlookcategory-get",
    label: { en: "Look up an Outlook category", es: "Consultar una categoría de Outlook", ja: "Outlook の分類項目を確認" },
    terms: "category color categoría color 分類 色", description: "Look up one Outlook category name and color code with a temporary reference for review.",
    paging: "single", fields: category, args: { categoryId: "id" }, ids: { "outlookCategory-id": "categoryId" },
    example: { categoryId: "categoryId" },
  }),
  defineRead({
    ...settings, op: "mail.rules.list", topic: "mail.rules", path: "/me/mailFolders/inbox/messageRules",
    revision: "2", produces: { field: "id", kind: "mail.rule" },
    operationId: "v1.0:api/mailfolder-list-messagerules.md#GET /me/mailFolders/inbox/messageRules",
    documentation: "mailfolder-list-messagerules",
    label: { en: "List Inbox rules", es: "Ver reglas de la bandeja de entrada", ja: "受信トレイのルール一覧" },
    terms: "rules inbox reglas bandeja 受信トレイ ルール", description: "List your Inbox rule names, order and enabled state.",
    paging: "page", fields: rule, example: { limit: 5 },
  }),
  defineRead({
    ...settings, op: "mail.rules.get", topic: "mail.rules", path: "/me/mailFolders/inbox/messageRules/{messageRule-id}",
    revision: "2", produces: { field: "id", kind: "mail.rule" },
    consumes: { ruleId: { kind: "mail.rule", from: ["mail.rules.list"] } },
    operationId: "v1.0:api/messagerule-get.md#GET /me/mailFolders/inbox/messageRules/{}", documentation: "messagerule-get",
    label: { en: "Check Inbox rule status", es: "Ver el estado de una regla", ja: "受信ルールの状態を確認" },
    terms: "rule status errors regla estado errores ルール 状態 エラー", description: "Check one Inbox rule for errors and editing restrictions.",
    paging: "single", fields: { ...rule, hasError: flag, isReadOnly: flag },
    args: { ruleId: "id" }, ids: { "messageRule-id": "ruleId" }, example: { ruleId: "ruleId" },
  }),
  defineRead({
    ...own, ...message, op: "mail.attachments.list", topic: "mail.attachments", scope: "Mail.Read",
    revision: "2", produces: { field: "id", kind: "mail.attachment" },
    path: "/me/messages/{message-id}/attachments", operationId: "me.messages.ListAttachments", documentation: "message-list-attachments",
    label: { en: "List message attachments", es: "Ver adjuntos de un mensaje", ja: "メッセージの添付ファイル一覧" },
    terms: "attachments files adjuntos archivos 添付 ファイル", description: "List attachment names, types, sizes and inline status on one message.",
    paging: "page", fields: attachment,
  }),
  defineRead({
    ...own, op: "mail.attachments.get", topic: "mail.attachments", scope: "Mail.Read",
    path: "/me/messages/{message-id}/attachments/{attachment-id}",
    operationId: "me.messages.GetAttachments", documentation: "attachment-get",
    args: { ...message.args, attachmentId: "id" }, ids: { ...message.ids, "attachment-id": "attachmentId" },
    example: { ...message.example, attachmentId: "attachmentId" },
    consumes: {
      ...message.consumes,
      attachmentId: { kind: "mail.attachment", from: ["mail.attachments.list"], parents: ["messageId"] },
    },
    paging: "single", fields: { ...attachment, lastModifiedDateTime: text }, produces: { field: "id", kind: "mail.attachment" },
    label: { en: "Check a message attachment", es: "Consultar un adjunto de un mensaje", ja: "メッセージの添付ファイルの詳細を確認" },
    terms: "attachment modified date adjunto fecha modificación 添付 更新日時",
    description: "Read the name, type, size, inline status and last change time of one message attachment without its contents.",
  }),
  defineRead({
    ...own, ...inFolder, op: "mail.attachments.inFolder", topic: "mail.attachments", scope: "Mail.Read",
    revision: "2", produces: { field: "id", kind: "mail.attachment" }, mailAttachmentParent: true,
    path: "/me/mailFolders/{mailFolder-id}/messages/{message-id}/attachments",
    operationId: "me.mailFolders.messages.ListAttachments", documentation: "message-list-attachments",
    label: { en: "List attachments by folder and message", es: "Ver adjuntos por carpeta y mensaje", ja: "フォルダー内のメッセージの添付一覧" },
    terms: "folder attachments carpeta adjuntos フォルダー 添付", description: "List attachment details on a message in a specified mail folder.",
    paging: "page", fields: attachment,
  }),
  defineRead({
    ...own, ...folder, op: "mail.folders.get", topic: "mail.folders", scope: "Mail.ReadBasic", version: "beta",
    revision: "2", produces: { field: "id", kind: "mail.folder" },
    path: "/me/mailFolders/{mailFolder-id}", operationId: "me.GetMailFolders", documentation: "mailfolder-get",
    label: { en: "Check mail folder details", es: "Consultar una carpeta de correo", ja: "メールフォルダーの詳細を確認" },
    terms: "folder counts unread carpeta recuento no_leídos フォルダー 件数 未読",
    description: "Read one mail folder's display name, built-in name, visibility and item counts.",
    paging: "single", fields: {
      id: "id", displayName: text, wellKnownName: text, isHidden: flag, childFolderCount: count, totalItemCount: count, unreadItemCount: count,
    },
  }),
  defineRead({
    ...own, ...folder, op: "mail.folders.operations", topic: "mail.folders", version: "beta", scope: "Mail.Read",
    revision: "2", produces: { field: "id", kind: "mail.folderOperation" },
    path: "/me/mailFolders/{mailFolder-id}/operations", operationId: "me.mailFolders.ListOperations",
    documentation: "mailfolder-list-operations",
    label: { en: "List folder operation statuses", es: "Ver operaciones de carpeta", ja: "フォルダー操作の状態一覧" },
    terms: "progress folder operations progreso carpeta operaciones 進捗 フォルダー 操作",
    description: "Check the status of long-running operations for one mail folder.",
    paging: "page", skipTop: true, skipSelect: true, fields: { id: "id", status: "string" },
  }),
  defineRead({
    ...own, op: "mail.folders.operation", topic: "mail.folders", version: "beta", scope: "Mail.Read",
    path: "/me/mailFolders/{mailFolder-id}/operations/{mailFolderOperation-id}", operationId: "me.mailFolders.GetOperations",
    documentation: "mailfolderoperation-get", paging: "single", skipSelect: true,
    args: { ...folder.args, operationId: "id" }, ids: { ...folder.ids, "mailFolderOperation-id": "operationId" },
    example: { ...folder.example, operationId: "operationId" },
    consumes: {
      ...verifiedFolder.consumes,
      operationId: { kind: "mail.folderOperation", from: ["mail.folders.operations"], parents: ["folderId"] },
    },
    fields: { id: "id", status: "string" }, produces: { field: "id", kind: "mail.folderOperation" },
    label: { en: "Check a folder operation", es: "Consultar una operación de carpeta", ja: "フォルダー操作の状態を確認" },
    terms: "operation progress status operación progreso estado 操作 進行 状態",
    description: "Read the current status of one operation listed for the selected mail folder.",
  }),
  defineRead({
    ...own, ...verifiedFolder, op: "mail.folders.messages", topic: "mail.folders", scope: "Mail.ReadBasic", version: "beta",
    path: "/me/mailFolders/{mailFolder-id}/messages", operationId: "me.mailFolders.ListMessages", documentation: "mailfolder-list-messages",
    label: { en: "List message subjects in a folder", es: "Ver asuntos de mensajes en una carpeta", ja: "フォルダー内のメッセージの件名一覧" },
    terms: "messages folder subjects mensajes carpeta asuntos メッセージ フォルダー 件名",
    description: "List subjects, read state and draft status with temporary message references bound to the selected folder.",
    paging: "page", matchArgs: { parentFolderId: "folderId" }, produces: { field: "id", kind: "mail.folderMessage" },
    fields: { id: "id", subject: text, isRead: flag, isDraft: flag },
  }),
  defineRead({
    ...own, ...inFolder, op: "mail.folders.message", topic: "mail.folders", scope: "Mail.ReadBasic",
    revision: "2", produces: { field: "id", kind: "mail.folderMessage" },
    path: "/me/mailFolders/{mailFolder-id}/messages/{message-id}", operationId: "me.mailFolders.GetMessages", documentation: "message-get",
    label: { en: "Check a message in a folder", es: "Consultar un mensaje de una carpeta", ja: "フォルダー内のメッセージを確認" },
    terms: "message status folder mensaje estado carpeta フォルダー メッセージ 状態",
    description: "Read the subject, categories, read state and draft status of one message in a folder.",
    paging: "single", matchArgs: { parentFolderId: "folderId" },
    fields: { id: "id", subject: text, categories: ["string"], isRead: flag, isDraft: flag },
  }),
  defineRead({
    ...own, ...message, op: "mail.messages.status", topic: "mail.messages", scope: "Mail.Read", version: "beta",
    revision: "2", produces: { field: "id", kind: "mail.message" },
    path: "/me/messages/{message-id}", operationId: "me.GetMessages", documentation: "message-get",
    label: { en: "Check message status", es: "Consultar el estado del mensaje", ja: "メッセージの状態を確認" },
    terms: "status unsubscribe draft estado baja borrador 状態 購読解除 下書き",
    description: "Check read, draft and attachment flags and whether Outlook offers unsubscribe. No request is sent to the sender.",
    paging: "single", fields: { id: "id", isRead: flag, isDraft: flag, hasAttachments: flag, unsubscribeEnabled: flag },
  }),
  defineRead({
    ...own, op: "mail.focused.overrides", topic: "mail.focused", scope: "Mail.Read",
    revision: "2", produces: { field: "id", kind: "mail.override" },
    path: "/me/inferenceClassification/overrides", operationId: "me.inferenceClassification.ListOverrides",
    documentation: "inferenceclassification-list-overrides",
    label: { en: "List Focused Inbox overrides", es: "Ver excepciones de la bandeja Prioritarios", ja: "優先受信トレイの例外一覧" },
    terms: "focused inbox overrides prioritarios excepciones 優先 受信トレイ 例外",
    description: "List sender addresses and how your Focused Inbox classifies those senders.",
    paging: "page", example: { limit: 5 }, fields: { id: "id", classifyAs: text, senderEmailAddress: { nullable: { address: text } } },
  }),
  defineRead({
    ...settings, op: "mail.settings.locale", topic: "mail.settings", path: "/me/mailboxSettings",
    operationId: "me.GetMailboxSettings", documentation: "user-get-mailboxsettings",
    label: { en: "Read mailbox regional settings", es: "Ver la configuración regional del buzón", ja: "メールボックスの地域設定を表示" },
    terms: "locale timezone language idioma zona_horaria 地域 タイムゾーン 言語",
    description: "Read your mailbox locale, time zone and date and time formats.",
    paging: "single", example: {}, fields: { language: { nullable: { locale: text } }, timeZone: text, dateFormat: text, timeFormat: text },
  }),
  defineRead({
    ...preference, op: "mail.settings.hours", path: "/me/mailboxSettings/workingHours",
    operationId: "v1.0:api/user-get-mailboxsettings.md#GET /me/mailboxSettings/workingHours",
    label: { en: "Read working hours", es: "Ver horario laboral", ja: "勤務時間を確認" },
    terms: "working days hours horario laboral días 勤務時間 曜日",
    description: "Read your configured working days, local hours and time zone name.",
    fields: { daysOfWeek: ["string"], startTime: "string", endTime: "string", timeZone: { name: "string" } },
  }),
  defineRead({
    ...preference, op: "mail.settings.replies", path: "/me/mailboxSettings/automaticRepliesSetting",
    operationId: "v1.0:api/user-get-mailboxsettings.md#GET /me/mailboxSettings/automaticRepliesSetting",
    label: { en: "Check automatic reply status", es: "Ver estado de respuestas automáticas", ja: "自動応答の状態を確認" },
    terms: "automatic replies out of office respuestas automáticas ausencia 自動応答 不在",
    description: "Check the automatic reply setting and schedule. Reply text is discarded.",
    fields: { status: "string", scheduledStartDateTime: instant, scheduledEndDateTime: instant },
  }),
  defineRead({
    ...location, op: "mail.folders.targets", path: "/me/mailFolders",
    operationId: "me.ListMailFolders", documentation: "user-list-mailfolders",
    label: { en: "Find top-level mail folders", es: "Buscar carpetas de correo principales", ja: "最上位のメールフォルダーを検索" },
    terms: "folder names carpetas nombres フォルダー 名前", example: { limit: 5 },
    description: "List top-level folder names and built-in names with temporary references for review.",
  }),
  defineRead({
    ...location, ...folder, op: "mail.folders.childTargets", path: "/me/mailFolders/{mailFolder-id}/childFolders",
    revision: "2",
    operationId: "me.mailFolders.ListChildFolders", documentation: "mailfolder-list-childfolders",
    label: { en: "Find mail subfolders", es: "Buscar subcarpetas de correo", ja: "メールのサブフォルダーを検索" },
    terms: "children subfolders subcarpetas フォルダー 子階層", matchArgs: { parentFolderId: "folderId" },
    description: "List child folder names and built-in names with temporary references for review.",
  }),
  defineRead({
    ...own, op: "mail.messages.targets", topic: "mail.messages", scope: "Mail.ReadBasic", version: "beta",
    path: "/me/messages", operationId: "me.ListMessages", documentation: "user-list-messages", paging: "page",
    label: { en: "List message flags and categories", es: "Ver marcas y categorías de mensajes", ja: "メッセージのフラグと分類項目を確認" },
    terms: "categories flags followup categorías marcas seguimiento フラグ 分類", example: { limit: 5 },
    description: "List message subjects, categories and follow-up flags with temporary references for review.",
    produces: { field: "id", kind: "mail.message" }, fields: {
      id: "id", subject: text, categories: ["string"], flag: { nullable: { flagStatus: "string" } },
    },
  }),
];

// Held independently from the existing list and mailbox-wide metadata lookup.
// Every input must originate in the same concrete folder and message.
export const folderAttachmentDetail = defineRead({
  ...own, ...inFolder, op: "mail.attachments.folderDetail", topic: "mail.attachments", scope: "Mail.Read",
  path: "/me/mailFolders/{mailFolder-id}/messages/{message-id}/attachments/{attachment-id}",
  operationId: "me.mailFolders.messages.GetAttachments", documentation: "attachment-get", mailAttachmentParent: true,
  args: { ...inFolder.args, attachmentId: "id" }, ids: { ...inFolder.ids, "attachment-id": "attachmentId" },
  example: { ...inFolder.example, attachmentId: "attachmentId" },
  consumes: {
    ...inFolder.consumes,
    attachmentId: { kind: "mail.attachment", from: ["mail.attachments.inFolder"], parents: ["folderId", "messageId"] },
  },
  produces: { field: "id", kind: "mail.attachment" }, paging: "single", fields: { ...attachment, lastModifiedDateTime: text },
  label: { en: "Check an attachment in a mail folder", es: "Consultar un adjunto en una carpeta de correo", ja: "メールフォルダー内の添付ファイルを確認" },
  terms: "attachment folder modified date file adjunto carpeta fecha de modificación 添付 フォルダー 更新日時",
  description: "Check one listed attachment’s name, type, size, inline status and last change time in the selected folder. Excludes file contents.",
});
