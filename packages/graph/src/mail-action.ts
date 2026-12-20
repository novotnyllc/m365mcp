import { createHash } from "node:crypto";
import { z } from "zod";
import type { EffectPlan } from "./effects.ts";
import { GraphError } from "./mail.ts";
import { referenceExample, referencePattern } from "./references.ts";
import type { GraphGrant, MailReader } from "./transport.ts";

const recall = "mail.recall";
const unsubscribe = "mail.unsubscribe";
const bulk = "mail.folders.markRead";
export type MailActionSpec = { mailAction: typeof recall | typeof unsubscribe | typeof bulk };

const version = "beta";
const method = "POST";
const revision = "1";
const folderPath = "/me/mailFolders/{mailFolder-id}";
const messagePath = "/me/messages/{message-id}";
const descriptors = {
  [recall]: {
    path: "/me/mailFolders/sentitems/messages/{message-id}/recall",
    operationId: "beta:api/message-recall.md#POST /me/mailFolders/sentitems/messages/{}/recall",
    documentation: "message-recall", target: "me", effect: "write", scope: "Mail.ReadWrite", requiresRights: ["mail.read"],
    label: { en: "Request message recall", es: "Solicitar la recuperación del mensaje", ja: "送信済みメッセージの取り消しを依頼" },
    terms: "recall sent recuperar enviados 送信済み 取り消し",
    description: "Request recall of one original message in your Sent Items folder.",
    guidance: {
      consequence: "Request recall from the recipients shown. They may be notified and may still have access to the message.",
      reconcile: "Check the recall report in Outlook before making another request.",
      changed: "Check the original message in Sent Items and review the recipients again.",
    },
  },
  [unsubscribe]: {
    path: "/users/{user-id}/messages/{message-id}/unsubscribe",
    operationId: "users.user.messages.message.unsubscribe", documentation: "message-unsubscribe",
    target: "users", effect: "send", scope: "Mail.Send", requiresRights: ["mail.read", "mail.send", "mail.remove"],
    label: { en: "Unsubscribe and move to Deleted Items", es: "Cancelar suscripción y mover a Elementos eliminados",
      ja: "配信停止を依頼して削除済みアイテムに移動" },
    terms: "unsubscribe newsletter cancelar suscripción boletín 配信停止 購読解除",
    description: "Email the reviewed unsubscribe command and move this message to Deleted Items.",
    guidance: {
      consequence: "Send the unsubscribe email from your account and move this message to Deleted Items. The sender controls future delivery.",
      reconcile: "Check Sent Items and Deleted Items in Outlook and confirm subscription status with the sender before another request.",
      changed: "Review the current message, email destination and unsubscribe command again.",
    },
  },
  [bulk]: {
    path: folderPath + "/updateAllMessagesReadState", operationId: "me.mailFolders.mailFolder.updateAllMessagesReadState",
    documentation: "mailfolder-updateallmessagesreadstate", target: "me", effect: "write", scope: "Mail.ReadWrite", requiresRights: [],
    label: { en: "Mark a folder read", es: "Marcar una carpeta como leída", ja: "フォルダー内をすべて既読にする" },
    terms: "mark all read marcar todo leído すべて既読 フォルダー",
    description: "Mark all messages in one folder read and suppress read receipts.",
    guidance: {
      consequence: "Mark every message in the folder at processing time as read, including new arrivals. Suppress read receipts.",
      reconcile: "Check the folder and the operation status in Outlook before another request.",
      changed: "Check the current folder and counts in Outlook and review this bulk change again.",
    },
  },
} as const;

function digest(value: unknown) {
  return createHash("sha256").update(JSON.stringify(value)).digest("base64url");
}

function check(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("unavailable");
}

const address = { emailAddress: { address: "string" } };
const source = { id: "id", changeKey: "string", parentFolderId: "id", subject: "string", isDraft: "boolean",
  sender: address, from: address, internetMessageId: "string", sentDateTime: "string" };
const folder = { id: "id", displayName: "string", wellKnownName: { nullable: "string" } };

export function compileMailAction(spec: MailActionSpec) {
  const op = spec.mailAction;
  check(Object.keys(spec).length === 1 && Object.hasOwn(descriptors, op));
  const descriptor = descriptors[op];
  const { operationId, target, effect, path, scope, documentation, description, terms } = descriptor;
  const label = Object.freeze(descriptor.label);
  const guidance = Object.freeze(descriptor.guidance);
  const requiresRights = Object.freeze(descriptor.requiresRights);
  const key = op === bulk ? "folderId" : "messageId";
  const consumes = op === bulk ? {
    folderId: { kind: "mail.folder", from: ["mail.folders.targets", "mail.folders.childTargets"], global: true as const },
  } : { messageId: { kind: "mail.message", from: ["mail.messages.targets"] } };
  const reference = z.string().regex(referencePattern);
  const schema = z.strictObject({ [key]: reference.describe("Temporary reference from " + Object.values(consumes)[0]?.from.join(" or ")) });
  const args = z.toJSONSchema(schema);
  const body = op === bulk ? { isRead: true, suppressReadReceipts: true } : null;
  function preflight(isFolder: boolean, projection: object) {
    return Object.freeze({
      id: op + (isFolder && op === recall ? ".folder" : ".preflight"), role: "preflight" as const, consumer: operationId,
      version, method: "GET", target: "me", effect: "read", authority: op, paging: "single",
      path: isFolder ? folderPath : messagePath, operationId: isFolder ? "me.GetMailFolders" : "me.GetMessages",
      documentation: isFolder ? "mailfolder-get" : "message-get", scope: isFolder ? "Mail.ReadWrite" : "Mail.Read",
      projection: JSON.stringify(projection), preconditions: JSON.stringify({ id: isFolder && op === recall ? "parentFolderId" : key }),
    });
  }
  const preflights = Object.freeze(op === bulk ? [
    preflight(true, { ...folder, unreadItemCount: "number", totalItemCount: "number", isHidden: "boolean" }),
  ] : op === recall ? [
    preflight(false, { ...source, toRecipients: [address], ccRecipients: [address], bccRecipients: [address] }),
    preflight(true, folder),
  ] : [
    preflight(false, { ...source, unsubscribeEnabled: "boolean", unsubscribeData: ["string"],
      internetMessageHeaders: [{ name: "string", value: "string" }] }),
  ]);
  const transport = Object.freeze({
    id: op, version, method, path, operationId, documentation, scope, target, effect, authority: op, role: "change" as const,
    paging: "single", projection: JSON.stringify({ status: "Accepted" }),
    preconditions: JSON.stringify({ args, consumes, requiresRights, ownOid: op === unsubscribe, body, status: 202, preflights }),
  });
  const limits = digest([1, transport, guidance, label.en]);
  const requiresAny = Object.freeze([Object.freeze(Object.values(consumes).flatMap(rule => rule.from))]);
  const right = Object.freeze({ id: op, revision, effect, label: label.en, description, scopes: Object.freeze([scope]), limits,
    ...(requiresRights.length && { requiresRights }), requiresAny });
  const result = "{intentId:string,status:string,approvalUrl?:string,id?:string,guidance?:string}";
  const operation = Object.freeze({ op, right: op, effect, topic: op === bulk ? "mail.folders" : "mail.messages",
    source: "Outlook", label, terms, example: Object.freeze({ [key]: referenceExample }), args, result,
    signature: op + "(" + key + ":string) -> " + result });
  function plan(_grant: GraphGrant, _input: unknown, _reader: MailReader): EffectPlan {
    throw new GraphError("unavailable");
  }
  return Object.freeze({ right, operation, transport, preflights, guidance, plan, requiresRights, requiresProof: true });
}
