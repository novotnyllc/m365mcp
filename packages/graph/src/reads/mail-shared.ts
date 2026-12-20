import { defineRead, type ReadContract } from "../contracts.ts";

const lookup = {
  source: "Directory", target: "users", topic: "mail.shared", method: "GET", effect: "read", version: "v1.0", revision: "1",
} as const;

// This lookup identifies the requested member only. It cannot establish access to their Inbox.
export const memberLookup = defineRead({
  ...lookup, op: "mail.shared.lookup", scope: "User.Read.All", path: "/users",
  operationId: "users.user.ListUser", documentation: "user-list", sharedMailboxMember: true,
  args: { email: "smtp" }, filter: { field: "mail", op: "eq", arg: "email" }, example: { email: "pat@example.invalid" },
  paging: "page", fields: { id: "guid", displayName: "string", mail: "string" },
  produces: { field: "id", kind: "mail.sharedPeer" },
  label: { en: "Find a member for delegated Inbox access", es: "Buscar a un miembro para acceso delegado al correo", ja: "代理アクセス先の受信トレイのメンバーを検索" },
  terms: "delegated inbox shared email acceso delegado correo compartido 代理アクセス 共有メール",
  description: "Verify one exact email address in your organization. Microsoft requires permission to read all user profiles. This lookup does not give Inbox access.",
});

const inbox = "/users/{user-id}/mailfolders('Inbox')";
const proof = "v1.0:concepts/outlook-share-messages-folders.md#GET /users/{}/mailfolders('Inbox')";
const delegated = {
  ...lookup, source: "Outlook", documentation: "outlook-share-messages-folders", sharedMailbox: true,
  scope: "Mail.Read.Shared", ids: { "user-id": "userId" }, args: { userId: "guid" },
  consumes: { userId: { kind: "mail.sharedPeer", from: ["mail.shared.lookup"] } },
  example: { userId: "11111111-1111-4111-8111-111111111111" },
} as const;
const inInbox = {
  ...delegated,
  args: { ...delegated.args, folderId: "id" }, example: { ...delegated.example, folderId: "folderId" },
  consumes: {
    ...delegated.consumes,
    folderId: { kind: "mail.sharedInbox", from: ["mail.shared.inbox"], parents: ["userId"] },
  },
  matchArgs: { parentFolderId: "folderId" }, produces: { field: "id", kind: "mail.sharedMessage" },
} as const;
const summary = {
  id: "id", subject: { nullable: "string" }, categories: ["string"], flag: { nullable: { flagStatus: "string" } },
} as const;

const selectedMessage = {
  ...inInbox, path: inbox + "/messages/{message-id}", operationId: proof + "/messages/{}",
  paging: "single", args: { ...inInbox.args, messageId: "id" }, ids: { ...inInbox.ids, "message-id": "messageId" },
  consumes: {
    ...inInbox.consumes,
    messageId: { kind: "mail.sharedMessage", from: ["mail.shared.messages"], parents: ["userId", "folderId"] },
  },
  example: { ...inInbox.example, messageId: "messageId" },
} as const;

export const sharedInboxReads: readonly ReadContract[] = [
  defineRead({
    ...delegated, op: "mail.shared.inbox", path: inbox, operationId: proof, paging: "single",
    fields: { id: "id", displayName: "string", totalItemCount: "number", unreadItemCount: "number" },
    produces: { field: "id", kind: "mail.sharedInbox" },
    label: { en: "Check a delegated Inbox", es: "Consultar una bandeja de entrada delegada", ja: "代理アクセス先の受信トレイを確認" },
    terms: "shared mailbox delegated inbox unread correo delegado compartido no leídos 共有メール 受信トレイ 未読",
    description: "Read the Inbox name and item counts for another member who has granted you access.",
  }),
  defineRead({
    ...inInbox, op: "mail.shared.messages", path: inbox + "/messages", operationId: proof + "/messages", paging: "page",
    fields: summary,
    label: { en: "List delegated Inbox messages", es: "Ver mensajes en una bandeja de entrada delegada", ja: "代理アクセス先の受信トレイのメッセージ一覧" },
    terms: "shared delegated inbox subjects categories flags correo delegado compartido asuntos marcas 代理アクセス 受信トレイ 件名 フラグ",
    description: "List message subjects, categories and follow-up flags in the selected member’s delegated Inbox.",
  }),
  defineRead({
    ...selectedMessage, op: "mail.shared.message",
    fields: { ...summary, isRead: "boolean", isDraft: "boolean", hasAttachments: "boolean" },
    label: { en: "Check a delegated Inbox message", es: "Consultar un mensaje de una bandeja de entrada delegada", ja: "代理アクセス先の受信トレイのメッセージを確認" },
    terms: "delegated shared inbox message details correo delegado compartido detalles 代理アクセス メール 詳細",
    description: "Read one delegated Inbox message’s subject, categories, flag, read state, draft status and attachment indicator.",
  }),
];

// The ordinary delegated Inbox detail never returns a body excerpt or addresses.
// Preview requires a separate selection even when the caller already has detail.
const mailboxAddress = { emailAddress: { address: "string" } } as const;
export const mailPreviewReads: readonly ReadContract[] = [
  defineRead({
    ...selectedMessage, op: "mail.shared.preview",
    fields: { id: "id", subject: summary.subject, from: mailboxAddress, sender: mailboxAddress,
      receivedDateTime: "string", isDraft: "boolean", bodyPreview: "string" },
    label: { en: "Preview one delegated Inbox message", es: "Ver un extracto de un mensaje delegado", ja: "代理アクセス先の受信メールをプレビュー" },
    terms: "shared delegated sender from message preview snippet remitente extracto vista previa 差出人 送信者 本文 プレビュー",
    description: "Read a selected non-draft Inbox message’s subject, From and sender addresses, receipt time and up to 255 characters of untrusted message text in another member’s delegated Inbox.",
  }),
];
