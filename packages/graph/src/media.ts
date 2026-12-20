import { Buffer } from "node:buffer";
import { validateJpeg } from "./jpeg.ts";
import { readBytes, readFileBytes } from "./bytes.ts";
import { documentByteLimit, documentMime, readDocument, type DocumentKind } from "./documents.ts";
import { namedRoot } from "./root-name.ts";
import { checkNamedFile, fileChecks, rootChecks, fileEvidence, type FileStamp } from "./file-evidence.ts";
import { memberAccount } from "./shared-mail.ts";
import { checkTaskSelf } from "./task-self.ts";
import { GraphError, id, object } from "./mail.ts";
import { locationMediaHelpers, readLocationMedia, type LocationMedia } from "./onenote-location-media.ts";
import { noteResourceHelpers, readNoteResource } from "./onenote-resource.ts";
import { extractNoteText } from "./reads/onenote-text.ts";
import type { ReadSpec } from "./contracts.ts";
import type { resolveReferences } from "./references.ts";

export type Media = LocationMedia | "textRange" | "textDownload" | DocumentKind | "todoText" | "photo" | "noteText" | "noteResource" | "transcript";
const item = "/drives/{drive-id}/items/{driveItem-id}";
const output = { base64: "string", mediaType: "string" };
const text = { text: "string" };

function reviewed(condition: unknown): asserts condition {
  if (!condition) throw new Error("Invalid media contract");
}

function same(a: Record<string, unknown>, b: Record<string, unknown>) {
  return Object.keys(a).length === Object.keys(b).length && Object.entries(a).every(([key, val]) => b[key] === val);
}

export function mediaSpec(spec: ReadSpec, bound: Set<string>) {
  reviewed(spec.method === "GET" && spec.binary && spec.paging === "single" && !spec.filter && !spec.matchArgs &&
    !spec.produces && !spec.expandParent && !spec.workbook && !spec.localItem);
  const { binary, args = {}, path, ids = {}, fields, consumes, documentation, scope, version } = spec;
  const source = (arg: string, kind: string, from: string[], parent?: string) => {
    const rule = consumes?.[arg];
    return rule?.kind === kind && rule.from.every(op => from.includes(op)) &&
      (parent ? rule.parents?.length === 1 && rule.parents[0] === parent && !rule.global : !rule.parents?.length);
  };
  if (binary === "todoText") {
    if (spec.taskSelf) {
      checkTaskSelf(spec);
      return;
    }
    reviewed(spec.op === "tasks.todo.attachmentText" && spec.revision === "1" && spec.target === "me" &&
      spec.topic === "tasks.todo" && spec.source === "To Do" && scope === "Tasks.Read" && version === "v1.0" &&
      spec.operationId === "me.todo.lists.tasks.GetAttachmentsContent" && documentation === "taskfileattachment-get" &&
      path === "/me/todo/lists/{todoTaskList-id}/tasks/{todoTask-id}/attachments/{attachmentBase-id}/$value" &&
      !spec.skipSelect && !spec.skipTop && !spec.pagingKey && same(fields, text) &&
      same(args, { todoListId: "id", todoTaskId: "id", attachmentId: "id" }) &&
      same(ids, { "todoTaskList-id": "todoListId", "todoTask-id": "todoTaskId", "attachmentBase-id": "attachmentId" }) &&
      JSON.stringify(consumes) === JSON.stringify({
        todoListId: { kind: "tasks.todo.list", from: ["tasks.todo.lists"] },
        todoTaskId: { kind: "tasks.todo.task", from: ["tasks.todo.tasks"], parents: ["todoListId"] },
        attachmentId: { kind: "tasks.todo.attachment", from: ["tasks.todo.attachments"], parents: ["todoListId", "todoTaskId"] },
      }));
    return;
  }
  if (binary === "photo") {
    reviewed(version === "v1.0" && documentation === "profilephoto-get" && same(fields, output));
    if (spec.op === "people.groups.image" || spec.op === "people.colleague.image") {
      reviewed(scope === "ProfilePhoto.Read.All" && (spec.groupMail === true || spec.sharedResource === "people"));
      return;
    }
    if (spec.ownPeople) {
      reviewed(scope === "Contacts.Read" && (spec.op === "people.personal.image" || spec.op === "people.personal.folderImage"));
      return;
    }
    if (path === "/me/photo/$value") reviewed(scope === "User.Read");
    else {
      reviewed(scope === "Contacts.Read" && ids["contact-id"] === "contactId" && args.contactId === "id");
      if (path === "/me/contacts/{contact-id}/photo/$value") {
        reviewed(source("contactId", "people.contact", ["people.contacts.list"]));
      } else {
        reviewed(path === "/me/contactfolders/{contactFolder-id}/contacts/{contact-id}/photo/$value" &&
          ids["contactFolder-id"] === "folderId" && args.folderId === "id" &&
          source("folderId", "people.folder", ["people.contacts.folders"]) &&
          source("contactId", "people.folderContact", ["people.contacts.inFolder"], "folderId"));
      }
    }
    return;
  }
  if (binary === "transcript") {
    reviewed(version === "v1.0" && documentation === "calltranscript-get" && scope === "OnlineMeetingTranscript.Read.All" &&
      path === "/me/onlineMeetings/{onlineMeeting-id}/transcripts/{callTranscript-id}/content" &&
      ids["onlineMeeting-id"] === "meetingId" && ids["callTranscript-id"] === "transcriptId" &&
      args.meetingId === "id" && args.transcriptId === "id" && same(fields, text) &&
      source("meetingId", "meetings.online", ["meetings.online.find"]) &&
      source("transcriptId", "meetings.transcript", ["meetings.transcripts.list"], "meetingId"));
    return;
  }
  if (binary === "noteLocationText" || binary === "noteLocationResource") return locationMediaHelpers(spec, bound);
  if (binary === "noteResource") return noteResourceHelpers(spec, bound);
  if (binary === "noteText") {
    reviewed(version === "v1.0" && documentation === "page-get" && spec.operationId === "me.onenote.GetPagesContent" &&
      path === "/me/onenote/pages/{onenotePage-id}/content" && ids["onenotePage-id"] === "pageId" &&
      args.pageId === "id" && same(fields, text) && consumes?.pageId?.global === true &&
      ((spec.op === "onenote.text" && scope === "Notes.Read" && source("pageId", "onenote.page", ["onenote.pages"])) ||
       (spec.op === "onenote.sharedText" && scope === "Notes.Read.All" &&
        source("pageId", "onenote.sharedPage", ["onenote.sharedPages"]))));
    return;
  }
  const download = binary === "textDownload";
  reviewed(scope === "Files.Read" && version === (download ? "v1.0" : "beta") &&
    documentation === (download ? "driveitem-get-content" : "driveitem-get-contentstream") &&
    path === item + (download ? "/content" : "/contentStream") &&
    ids["drive-id"] === "driveId" && ids["driveItem-id"] === "driveItemId" &&
    args.driveId === "driveId" && args.driveItemId === "driveItemId" &&
    source("driveId", "files.drive", ["files.drives.list"]) &&
    source("driveItemId", "files.driveItem", ["files.drive.root.children.list", "files.drive.item.children.list",
      ...(!download ? [namedRoot] : [])], "driveId"));
  if (binary === "textRange" || download) {
    reviewed(same(fields, { ...output, offset: "number", total: "number" }) &&
      args.offset === "integer" && args.length === "integer");
    bound.add("offset");
    bound.add("length");
  } else {
    reviewed(Object.hasOwn(documentMime, binary) &&
      same(fields, { format: "string", text: "string", truncated: "boolean", source: "string" }));
  }
  return [{ operationId: "drives.GetItems", version: "v1.0", method: "GET", path: item,
    documentation: "driveitem-get", scope, consumer: spec.operationId, authority: spec.op, body: null }];
}

type Data = Record<string, unknown>;
export type MediaCall = {
  url: string; accept: string; range?: string; anonymous?: true;
  parse(response: Response, signal: AbortSignal, check: () => void): Promise<Data>;
};

function invalid(): never {
  throw new GraphError("provider_error");
}

function location(response: Response) {
  void response.body?.cancel().catch(() => {});
  const destination = response.headers.get("location");
  if (response.status !== 302 || response.redirected || !destination ||
    !/^https:\/\/[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.files\.1drv\.com\/[a-zA-Z0-9_-]{1,2048}$/.test(destination)) invalid();
  return destination;
}

function utf8(bytes: Uint8Array) {
  try {
    const value = new TextDecoder("utf-8", { fatal: true }).decode(bytes);
    if (/\p{Cc}/u.test(value.replaceAll(/[\t\n\r]/g, ""))) invalid();
    return value;
  } catch {
    invalid();
  }
}

function todoAttachment(url: URL, args: unknown, tid: string, oid: string | undefined,
  proof: Awaited<ReturnType<typeof resolveReferences>> | undefined): MediaCall {
  const keys = ["todoListId", "todoTaskId", "attachmentId"];
  const self = proof?.ancestors.some(a => a.id === "tasks.todo.self.attachments");
  const prefix = self ? "tasks.todo.self." : "tasks.todo.";
  if (self) memberAccount({ tid, oid });
  if (!proof || !object(args) || Object.keys(args).length !== keys.length ||
      !keys.every(key => typeof args[key] === "string" && id.test(args[key]) && args[key] === proof.args[key]) ||
      !["lists", "tasks", "attachments"].every(op => proof.ancestors.some(a => a.id === prefix + op))) {
    throw new GraphError("invalid_arguments");
  }
  const [list, task, attachment] = keys.map(key => encodeURIComponent(String(args[key])));
  const subject = self ? "users/" + oid : "me";
  if (url.href !== "https://graph.microsoft.com/v1.0/" + subject + "/todo/lists/" + list + "/tasks/" + task +
      "/attachments/" + attachment + "/$value") throw new GraphError("invalid_arguments");
  const accept = "text/plain";
  return { url: url.href, accept, async parse(response, signal, check) {
    if (response.status === 403) {
      void response.body?.cancel().catch(() => {});
      throw new GraphError("unavailable");
    }
    const body = utf8(await readBytes(response, { limit: 4096, accept: [accept] }, signal, check));
    // Inspect normalized text for disguised links. Return the original as inert data only.
    const normalized = body.normalize("NFKC");
    if (!normalized.trim() || /[^\p{L}\p{M}\p{N}\p{Zs}\t\n\r.,!?'"‘’“”()\-–—]/u.test(normalized) ||
        /[\p{L}\p{N}]\.[\p{L}\p{N}]/u.test(normalized)) invalid();
    return { text: body };
  } };
}

function simpleMedia(binary: "photo" | "noteText" | "transcript", url: string): MediaCall {
  const accept = binary === "photo" ? ["image/jpeg", "image/jpg"] : binary === "noteText" ? ["text/html"] : ["text/vtt"];
  return { url, accept: accept.join(", "), async parse(response, signal, check) {
    if (response.status === 403) {
      void response.body?.cancel().catch(() => {});
      throw new GraphError("unavailable");
    }
    const limit = binary === "photo" ? 10_000 : binary === "noteText" ? 65_536 : 12_000;
    const bytes = await readBytes(response, { limit, accept }, signal, check);
    if (binary === "photo") {
      validateJpeg(bytes);
      return { mediaType: "image/jpeg", base64: Buffer.from(bytes).toString("base64") };
    }
    const body = utf8(bytes);
    if (binary === "noteText") return { text: extractNoteText(body) };
    if (!/^WEBVTT(?:[ \t][^\r\n]*)?\r?\n/.test(body)) invalid();
    return { text: body };
  } };
}

function partial(url: string, download: boolean, stamp: FileStamp, offset: number, length: number): MediaCall {
  const extent = offset + "-" + (offset + length - 1);
  const accept = download ? ["text/plain", "application/octet-stream"] : ["text/plain"];
  return { url, range: "bytes=" + extent, accept: accept.join(", "), anonymous: download || undefined,
    async parse(response, signal, check) {
      const bytes = await readBytes(response, { accept, length, limit: 8192, range: "bytes " + extent + "/" + stamp.size }, signal, check);
      utf8(bytes);
      return { mediaType: "text/plain", base64: Buffer.from(bytes).toString("base64"), offset, total: stamp.size };
    } };
}

export async function readMedia(binary: Media, url: URL, tid: string, args: unknown,
  proof: Awaited<ReturnType<typeof resolveReferences>> | undefined,
  metadata: (url: string) => Promise<Data>, send: (call: MediaCall) => Promise<Data>, oid?: string) {
  if (binary === "todoText") return send(todoAttachment(url, args, tid, oid, proof));
  if (binary === "noteLocationText" || binary === "noteLocationResource") {
    return readLocationMedia(binary, url, args, proof, metadata, send, simpleMedia("noteText", url.href));
  }
  if (binary === "noteResource") return readNoteResource(url, args, proof, metadata, send);
  if (binary === "photo" || binary === "noteText" || binary === "transcript") return send(simpleMedia(binary, url.href));
  const stamp = proof?.files.get("driveItemId");
  const range = binary === "textRange" || binary === "textDownload";
  if (!object(args) || typeof args.driveId !== "string" || typeof args.driveItemId !== "string" ||
      !stamp || !proof?.business.has("driveId") || stamp.kind !== (range ? "text" : binary)) {
    throw new GraphError("invalid_arguments");
  }
  const { offset, length, driveId, driveItemId } = args;
  const expected = stamp.parentId ? { driveId, parentId: stamp.parentId } : undefined;
  if (!range && stamp.size > documentByteLimit) throw new GraphError("too_large");
  const target = new URL(url.href);
  target.pathname = target.pathname.replace(/^\/beta\//, "/v1.0/").replace(/\/content(?:Stream)?$/, "");
  const named = proof.ancestors.some(issuer => issuer.id === namedRoot);
  target.searchParams.set("$select", (named ? rootChecks : fileChecks).join(","));
  async function verify() {
    const row = await metadata(target.href);
    if (named) return checkNamedFile(row, tid, { driveId, driveItemId }, stamp);
    if (Object.hasOwn(row, "@odata.nextLink") || Object.hasOwn(row, "@odata.deltaLink") ||
        row.id !== driveItemId || !object(row.parentReference) || row.parentReference.driveId !== driveId ||
        fileEvidence(row, tid, expected)?.digest !== stamp?.digest) invalid();
  }
  let data;
  if (range) {
    if (typeof offset !== "number" || typeof length !== "number" || offset < 0 || length < 1 ||
      length > 8192 || offset > stamp.size - length) throw new GraphError("invalid_arguments");
    await verify();
    let destination = url.href;
    if (binary === "textDownload") {
      const redirect = await send({ url: url.href, accept: "text/plain", async parse(response) {
        return { destination: location(response) };
      } });
      if (typeof redirect.destination !== "string") invalid();
      destination = redirect.destination;
    }
    data = await send(partial(destination, binary === "textDownload", stamp, offset, length));
  } else {
    await verify();
    data = await send({ url: url.href, accept: documentMime[binary], async parse(response, signal, check) {
      return readDocument(binary, await readFileBytes(response, stamp, signal, check));
    } });
  }
  await verify();
  return data;
}
