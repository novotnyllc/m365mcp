import { ownerEvidence } from "./areas/file-owner.proofs.ts";
import assert from "node:assert/strict";
import type { Source } from "./families.ts";
import type { Transport } from "./resolution.ts";
import { noteLocationEvidence } from "./resolution-onenote-locations.ts";
import { verifyWorkbookChain } from "./resolution-workbook.ts";

const item = "/drives/{drive-id}/items/{driveItem-id}";
const photos = new Map([
  ["v1.0:users.GetPhotoContent", "ProfilePhoto.Read.All"],
  ["v1.0:groups.GetPhotoContent", "ProfilePhoto.Read.All"],
  ["v1.0:me.GetPhotoContent", "User.Read"],
  ["v1.0:users.contacts.GetPhotoContent", "Contacts.Read"],
  ["v1.0:api/profilephoto-get.md#GET /users/{}/contactfolders/{}/contacts/{}/photo/$value", "Contacts.Read"],
  ["v1.0:me.contacts.GetPhotoContent", "Contacts.Read"],
  ["v1.0:api/profilephoto-get.md#GET /me/contactfolders/{}/contacts/{}/photo/$value", "Contacts.Read"],
]);
export const stream = "beta:drives.GetItemsContentStream";
export const transcript = "v1.0:me.onlineMeetings.GetTranscriptsContent";

export function mediaEvidence(t: Transport, source: Source, registry: ReadonlyMap<string, Transport>,
  lookup: (id: string) => { source: Source; group: { status: string; effect: string } } | undefined,
  pages: ReadonlyMap<string, readonly string[]>) {
  if (t.id.startsWith("files.owner.") || JSON.parse(t.preconditions).ownerFile) {
    return ownerEvidence(t, source, registry, lookup, pages);
  }
  const { binary, binaryHelpers, consumes, ids, args, produces, mailAttachmentHelpers } = JSON.parse(t.preconditions);
  const detail = t.operationId === "me.mailFolders.messages.GetAttachments";
  const attachment = detail ? "me.mailFolders.messages.GetAttachments" : "me.mailFolders.messages.ListAttachments";
  if (mailAttachmentHelpers !== undefined || t.operationId === attachment) {
    const operationId = "me.mailFolders.GetMessages";
    const key = "v1.0:" + operationId;
    const path = "/me/mailFolders/{mailFolder-id}/messages/{message-id}";
    const parent = lookup(key);
    assert(t.id === (detail ? "mail.attachments.folderDetail" : "mail.attachments.inFolder") && t.authority === t.id &&
      t.version === "v1.0" && t.target === "me" &&
      t.method === "GET" && t.effect === "read" && t.paging === (detail ? "single" : "page") && t.scope === "Mail.Read" &&
      t.path === path + (detail ? "/attachments/{attachment-id}" : "/attachments") && t.operationId === attachment &&
      t.documentation === (detail ? "attachment-get" : "message-list-attachments") &&
      source.id === "v1.0:" + attachment && !binary && !binaryHelpers, "unexpected attachment helper");
    assert(parent && parent.group.status === "review" && parent.group.effect === "read" &&
      parent.source.kind === "operation" && parent.source.topic === "Mail" && parent.source.id === key &&
      parent.source.path === path && parent.source.method === "GET" && parent.source.documentation.includes("message-get") &&
      parent.source.scopes.includes(t.scope) && pages.get("v1.0:api/message-get.md")?.includes(t.scope),
    "unverified attachment parent");
    const text = { nullable: "string" };
    assert.deepEqual(JSON.parse(t.projection), { id: "id", name: text, contentType: text, size: "number", isInline: "boolean",
      ...(detail && { lastModifiedDateTime: text }) });
    assert.deepEqual(args, { folderId: "id", messageId: "id", ...(detail && { attachmentId: "id" }) });
    assert.deepEqual(ids, { "mailFolder-id": "folderId", "message-id": "messageId", ...(detail && { "attachment-id": "attachmentId" }) });
    assert.deepEqual(produces, { field: "id", kind: "mail.attachment" });
    assert.deepEqual(consumes, { folderId: { kind: "mail.folder", from: ["mail.folders.get"] },
      messageId: { kind: "mail.folderMessage", from: ["mail.folders.messages"], parents: ["folderId"] },
      ...(detail && { attachmentId: { kind: "mail.attachment", from: ["mail.attachments.inFolder"], parents: ["folderId", "messageId"] } }) });
    assert.deepEqual(mailAttachmentHelpers, [{ operationId, method: "GET", version: "v1.0", path,
      documentation: "message-get", scope: t.scope, consumer: attachment, authority: t.id,
      body: null, select: ["id", "parentFolderId"] }], "attachment parent check drift");
    return [key];
  }
  if (binary === "noteLocationText" || binary === "noteLocationResource") {
    const checks = noteLocationEvidence(t, source, registry, lookup, pages);
    assert(checks?.length === (binary === "noteLocationText" ? 2 : 3), "missing location and page checks");
    return checks;
  }
  if (binary === "noteResource" || source.id === "v1.0:me.onenote.GetResourcesContent") {
    const shared = t.id === "onenote.sharedResource";
    const scope = shared ? "Notes.Read.All" : "Notes.Read";
    assert(binary === "noteResource" && (shared || t.id === "onenote.resource") &&
      source.id === "v1.0:me.onenote.GetResourcesContent" && t.operationId === "me.onenote.GetResourcesContent" &&
      t.version === "v1.0" && t.method === "GET" && t.target === "me" && t.scope === scope &&
      t.authority === t.id && t.documentation === "resource-get" && t.effect === "read" && t.paging === "single" &&
      t.path === "/me/onenote/resources/{onenoteResource-id}/content", "invalid notebook resource authority");
    const common = { version: "v1.0", method: "GET", scope, authority: t.id, consumer: t.operationId,
      documentation: "page-get", body: null };
    const path = "/me/onenote/pages/{onenotePage-id}";
    const helpers = [
      { ...common, operationId: "me.onenote.GetPages", path, select: "id,lastModifiedDateTime", expand: "parentNotebook,parentSection" },
      { ...common, operationId: "me.onenote.GetPagesContent", path: path + "/content" },
    ];
    assert.deepEqual(JSON.parse(t.preconditions), {
      args: { notebookId: "id", sectionId: "id", pageId: "id", index: "integer", image: "boolean" },
      consumes: {
        notebookId: { kind: shared ? "onenote.sharedNotebook" : "onenote.notebook",
          from: [shared ? "onenote.sharedNotebooks" : "onenote.notebooks"] },
        sectionId: { kind: shared ? "onenote.sharedSection" : "onenote.section",
          from: [shared ? "onenote.sharedNotebookSections" : "onenote.notebookSections"], parents: ["notebookId"] },
        pageId: { kind: shared ? "onenote.sharedPage" : "onenote.page",
          from: [shared ? "onenote.sharedPages" : "onenote.pages"], parents: ["sectionId"] },
      }, binary, binaryHelpers: helpers,
    });
    assert.deepEqual(JSON.parse(t.projection), { mediaType: "string", text: "string", base64: "string" });
    return helpers.map(helper => {
      const key = "v1.0:" + helper.operationId;
      const row = lookup(key);
      assert(row?.group.status === "review" && row.group.effect === "read" && row.source.kind === "operation" &&
        row.source.id === key && row.source.operationId === helper.operationId && row.source.version === helper.version &&
        row.source.topic === "OneNote" && row.source.selector === "me" && row.source.path === helper.path &&
        row.source.method === "GET" && !row.source.body && row.source.documentation.includes(helper.documentation) &&
        row.source.scopes.includes(scope) && pages.get("v1.0:api/page-get.md")?.includes(scope),
      "unverified OneNote resource helper");
      return key;
    });
  }
  const self = t.id === "tasks.todo.self.attachmentText";
  const prefix = self ? "tasks.todo.self." : "tasks.todo.";
  const selector = self ? "users" : "me";
  const todo = selector + ".todo.lists.tasks.GetAttachmentsContent";
  if (binary === "todoText" || t.id === prefix + "attachmentText" ||
      /^(?:me|users)\.todo\.lists\.tasks\.GetAttachmentsContent$/.test(t.operationId) ||
      /^v1\.0:(?:me|users)\.todo\.lists\.tasks\.GetAttachmentsContent$/.test(source.id)) {
    assert(binary === "todoText" && t.id === prefix + "attachmentText" && t.authority === t.id &&
      t.operationId === todo && t.documentation === "taskfileattachment-get" && t.method === "GET" &&
      t.version === "v1.0" && t.target === selector && t.scope === "Tasks.Read" && t.paging === "single" &&
      t.effect === "read" && t.path === (self ? "/users/{user-id}" : "/me") + "/todo/lists/{todoTaskList-id}/tasks/{todoTask-id}/attachments/{attachmentBase-id}/$value" &&
      source.id === "v1.0:" + todo && source.kind === "operation" && source.operationId === todo && source.topic === "Tasks" &&
      source.path === t.path && source.method === "GET" && source.selector === selector && source.version === t.version &&
      !source.body && source.documentation.includes(t.documentation) && source.scopes.includes(t.scope) &&
      pages.get("v1.0:api/taskfileattachment-get.md")?.includes(t.scope), "invalid To Do attachment text authority");
    assert.deepEqual(source.parameters, [...(self ? ["user-id"] : []), "todoTaskList-id", "todoTask-id", "attachmentBase-id"]);
    assert.deepEqual(JSON.parse(t.preconditions), {
      args: { todoListId: "id", todoTaskId: "id", attachmentId: "id" },
      ids: { "todoTaskList-id": "todoListId", "todoTask-id": "todoTaskId", "attachmentBase-id": "attachmentId" },
      consumes: {
        todoListId: { kind: prefix + "list", from: [prefix + "lists"] },
        todoTaskId: { kind: prefix + "task", from: [prefix + "tasks"], parents: ["todoListId"] },
        attachmentId: { kind: prefix + "attachment", from: [prefix + "attachments"], parents: ["todoListId", "todoTaskId"] },
      }, ...(self && { taskSelf: true }), binary,
    });
    assert.deepEqual(JSON.parse(t.projection), { text: "string" });
    return;
  }
  if (!binary) {
    assert(binaryHelpers === undefined, "orphan media helper");
    assert(!photos.has(source.id) && source.id !== transcript && source.id !== stream &&
      source.id !== "v1.0:drives.GetItemsContent" && source.id !== "v1.0:me.onenote.GetPagesContent", "missing media contract");
    return;
  }
  assert(t.method === "GET" && t.effect === "read" && t.paging === "single" && t.authority === t.id,
    "unexpected media authority");
  if (binary === "photo") {
    assert(photos.get(source.id) === t.scope && t.documentation === "profilephoto-get" &&
      !binaryHelpers && (source.id === "v1.0:me.GetPhotoContent" || consumes?.contactId || t.scope === "ProfilePhoto.Read.All"), "invalid photo binding");
    if (t.scope === "ProfilePhoto.Read.All") {
      const group = source.id === "v1.0:groups.GetPhotoContent";
      assert(t.id === (group ? "people.groups.image" : "people.colleague.image"));
      assert.deepEqual(consumes, group ? { groupId: { kind: "mail.group", from: ["mail.groups.memberships"] } } :
        { userId: { kind: "people.member", from: ["people.directory.member"] } });
    } else if (t.target === "users") {
      const folder = source.kind === "documentation";
      assert(JSON.parse(t.preconditions).ownPeople === true && t.id === (folder ? "people.personal.folderImage" : "people.personal.image"));
      assert.deepEqual(consumes, folder ? {
        folderId: { kind: "people.folder", from: ["people.contacts.folders"] },
        contactId: { kind: "people.personal.folderContact", from: ["people.personal.inFolder"], parents: ["folderId"] },
      } : { contactId: { kind: "people.personal.contact", from: ["people.personal.contacts"] } });
    }
    assert.deepEqual(JSON.parse(t.projection), { base64: "string", mediaType: "string" });
    return;
  }
  if (binary === "noteText") {
    const shared = t.id === "onenote.sharedText";
    assert(source.id === "v1.0:me.onenote.GetPagesContent" && t.documentation === "page-get" &&
      (shared || t.id === "onenote.text") && t.scope === (shared ? "Notes.Read.All" : "Notes.Read") &&
      t.version === "v1.0" && binaryHelpers === undefined, "invalid page text binding");
    assert.deepEqual(ids, { "onenotePage-id": "pageId" });
    assert.deepEqual(args, { pageId: "id" });
    assert.deepEqual(consumes, { pageId: { kind: shared ? "onenote.sharedPage" : "onenote.page",
      from: [shared ? "onenote.sharedPages" : "onenote.pages"], global: true } });
    assert.deepEqual(JSON.parse(t.projection), { text: "string" });
    return;
  }
  if (binary === "transcript") {
    assert(source.id === transcript && t.documentation === "calltranscript-get" && t.scope === "OnlineMeetingTranscript.Read.All" &&
      !binaryHelpers && consumes?.meetingId && consumes.transcriptId, "invalid transcript binding");
    assert.deepEqual(consumes.transcriptId.parents, ["meetingId"]);
    assert.deepEqual(JSON.parse(t.projection), { text: "string" });
    return;
  }
  const download = binary === "textDownload";
  const office = ["docx", "xlsx", "pptx"].includes(binary);
  assert((download || binary === "textRange" || office) && t.scope === "Files.Read" &&
    source.id === (download ? "v1.0:drives.GetItemsContent" : stream) &&
    t.documentation === (download ? "driveitem-get-content" : "driveitem-get-contentstream"),
  "unexpected file content source");
  assert.equal(t.authority, office ? "files.document." + binary : "files." + binary, "wrong file format authority");
  assert.deepEqual(args, { driveId: "driveId", driveItemId: "driveItemId",
    ...(!office && { offset: "integer", length: "integer" }) }, "unexpected file arguments");
  assert.deepEqual(ids, { "drive-id": "driveId", "driveItem-id": "driveItemId" });
  assert.deepEqual(JSON.parse(t.projection), office ?
    { format: "string", text: "string", truncated: "boolean", source: "string" } :
    { base64: "string", mediaType: "string", offset: "number", total: "number" });
  const sourceId = "v1.0:drives.GetItems";
  const helper = lookup(sourceId);
  assert(helper?.group.status === "review" && helper.group.effect === "read" && helper.source.kind === "operation" &&
    helper.source.version === "v1.0" && helper.source.method === "GET" && helper.source.path === item &&
    helper.source.operationId === "drives.GetItems" && helper.source.documentation.includes("driveitem-get") &&
    helper.source.scopes.includes("Files.Read") && pages.get("v1.0:api/driveitem-get.md")?.includes("Files.Read"),
  "missing file metadata source");
  assert.deepEqual(binaryHelpers, [{ operationId: "drives.GetItems", version: "v1.0", method: "GET",
    path: item, documentation: "driveitem-get", scope: "Files.Read", consumer: t.operationId, authority: t.id, body: null }]);
  verifyWorkbookChain(t, registry, "fileEvidence");
  return [sourceId];
}
