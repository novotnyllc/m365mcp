import type { ReadSpec } from "./contracts.ts";
import { GraphError, object } from "./mail.ts";

const folder = "/me/mailFolders/{mailFolder-id}/messages/{message-id}";
const helper = {
  operationId: "me.mailFolders.GetMessages", method: "GET", version: "v1.0", path: folder,
  documentation: "message-get", scope: "Mail.Read", consumer: "me.mailFolders.messages.ListAttachments",
  authority: "mail.attachments.inFolder", body: null, select: ["id", "parentFolderId"],
} as const;

const detail = {
  ...helper, consumer: "me.mailFolders.messages.GetAttachments", authority: "mail.attachments.folderDetail",
} as const;

export function folderAttachment(spec: ReadSpec) {
  const path = folder + "/attachments";
  return spec.op === helper.authority || spec.op === detail.authority || spec.path === path ||
    spec.path === path + "/{attachment-id}" || spec.operationId === helper.consumer || spec.operationId === detail.consumer;
}

function text(value: unknown) {
  return object(value) && Object.keys(value).length === 1 && value.nullable === "string";
}

export function attachmentHelpers(spec: Extract<ReadSpec, { method: "GET" }>) {
  const { folderId, messageId, attachmentId } = spec.consumes ?? {};
  const single = spec.op === detail.authority;
  const expected = single ? detail : helper;
  if (single && (spec.args?.attachmentId !== "id" || spec.ids?.["attachment-id"] !== "attachmentId" ||
      attachmentId?.kind !== "mail.attachment" || attachmentId.from.length !== 1 || attachmentId.from[0] !== helper.authority ||
      attachmentId.global || JSON.stringify(attachmentId.parents) !== '["folderId","messageId"]' ||
      !text(spec.fields.lastModifiedDateTime))) throw new Error("Invalid selected attachment");
  const fields = spec.fields;
  if (spec.mailAttachmentParent !== true || spec.op !== expected.authority || spec.version !== helper.version ||
      spec.operationId !== expected.consumer || spec.documentation !== (single ? "attachment-get" : "message-list-attachments") ||
      spec.scope !== helper.scope || spec.path !== folder + (single ? "/attachments/{attachment-id}" : "/attachments") ||
      spec.paging !== (single ? "single" : "page") || spec.target !== "me" || folderId?.global || messageId?.global ||
      spec.skipSelect || spec.filter || spec.matchArgs || spec.skipTop ||
      spec.ids?.["mailFolder-id"] !== "folderId" || spec.ids["message-id"] !== "messageId" ||
      spec.args?.folderId !== "id" || spec.args.messageId !== "id" ||
      folderId?.kind !== "mail.folder" || folderId.from.length !== 1 || folderId.from[0] !== "mail.folders.get" ||
      folderId.parents?.length || messageId?.kind !== "mail.folderMessage" ||
      messageId.from.length !== 1 || messageId.from[0] !== "mail.folders.messages" ||
      messageId.parents?.length !== 1 || messageId.parents[0] !== "folderId" ||
      spec.produces?.kind !== "mail.attachment" || spec.produces.field !== "id" ||
      Object.keys(fields).length !== (single ? 6 : 5) || fields.id !== "id" || !text(fields.name) || !text(fields.contentType) ||
      fields.size !== "number" || fields.isInline !== "boolean") throw new Error("Invalid folder attachment contract");
  return [expected];
}

// Attachment rows lack a parent ID. Check the same message before and after
// every page, using only the protected selectors from this compiled operation.
export function attachmentParent(args: Record<string, unknown>) {
  const { folderId, messageId } = args;
  if (typeof folderId !== "string" || typeof messageId !== "string") throw new GraphError("invalid_arguments");
  const path = folder.replace("{mailFolder-id}", encodeURIComponent(folderId)).replace("{message-id}", encodeURIComponent(messageId));
  const url = new URL("https://graph.microsoft.com/" + helper.version + path);
  url.searchParams.set("$select", helper.select.join(","));
  return async (send: (url: string) => Promise<Record<string, unknown>>) => {
    const row = await send(url.href);
    if (row.id !== messageId || row.parentFolderId !== folderId ||
        Object.hasOwn(row, "@odata.nextLink") || Object.hasOwn(row, "@odata.deltaLink")) throw new GraphError("provider_error");
  };
}
