import { createHash } from "node:crypto";
import { z } from "zod";
import { GraphError, object } from "./mail.ts";
import { documentMime } from "./documents.ts";
import { identifiers } from "./projection.ts";

export const fileChecks = ["id", "name", "size", "file", "folder", "package", "remoteItem", "parentReference",
  "sharepointIds", "eTag", "cTag", "audio", "video", "image", "photo", "shared", "deleted", "malware",
  "pendingOperations", "specialFolder", "bundle"] as const;
export const rootChecks = ["root", ...fileChecks] as const;
export const fileStamp = z.strictObject({
  kind: z.enum(["text", "docx", "xlsx", "pptx"]), size: z.int().positive(),
  parentId: identifiers.driveItemId.optional(), digest: z.string().regex(/^[a-zA-Z0-9_-]{43}$/),
});
export type FileStamp = z.infer<typeof fileStamp>;

const types = { text: "text/plain", ...documentMime };
const version = z.string().regex(/^[^\p{Cc}\p{Cs}]{1,512}$/u);
function guid(value: unknown) {
  const result = identifiers.guid.safeParse(value);
  return result.success ? result.data.toLowerCase() : undefined;
}

export type VerifiedParent = { driveId: string; parentId: string };

// A business drive can omit the composite parent site ID. Always require
// all four SharePoint GUIDs. A supplied composite must corroborate both IDs.
export function fileRealm(row: Record<string, unknown>, tid: string, expected?: VerifiedParent) {
  const { sharepointIds: ids, parentReference: parent } = row;
  if (!object(ids) || !object(parent)) return;
  const siteId = guid(ids.siteId), webId = guid(ids.webId), listId = guid(ids.listId), tenantId = guid(ids.tenantId);
  if (!siteId || !webId || !listId || !tenantId || tenantId !== tid.toLowerCase()) return;
  if (expected && (!identifiers.driveId.safeParse(expected.driveId).success ||
      !identifiers.driveItemId.safeParse(expected.parentId).success ||
      parent.driveId !== expected.driveId || parent.id !== expected.parentId)) return;
  // Some business-drive receipts return the collection GUID alone. It can
  // corroborate an independently verified parent, never establish one.
  if (guid(parent.siteId)) {
    if (!expected || guid(parent.siteId) !== siteId) return;
  } else if (parent.siteId != null) {
    const parsed = identifiers.siteId.safeParse(parent.siteId);
    if (!parsed.success || !parsed.data.toLowerCase().endsWith("," + siteId + "," + webId)) return;
  }
  return { tenantId, siteId, webId, listId };
}

export function rootDigest(realm: NonNullable<ReturnType<typeof fileRealm>>, driveId: string, id: unknown) {
  return createHash("sha256").update(JSON.stringify([realm, driveId, id])).digest("base64url");
}

// A selected root can authorize a new name or corroborate a single-file lookup.
// No root ETag can authorize a replacement or stand in for a file tag.
export function rootEvidence(row: unknown, tid: string, driveId: string) {
  if (!object(row) || !object(row.root) || !object(row.folder) || !object(row.parentReference) ||
      !identifiers.driveId.safeParse(driveId).success || row.parentReference.driveId !== driveId ||
      row.parentReference.shareId != null || row.parentReference.id != null ||
      row.parentReference.driveType != null && row.parentReference.driveType !== "business" ||
      !identifiers.driveItemId.safeParse(row.id).success ||
      ["file", "remoteItem", "shared", "deleted", "malware", "pendingOperations", "specialFolder", "bundle",
        "audio", "video", "image", "photo", "package", "@odata.nextLink"].some(key => row[key] != null)) return;
  const realm = fileRealm(row, tid);
  if (!realm) return;
  return rootDigest(realm, driveId, row.id);
}

// Compare the authenticated file's complete realm with the independently
// sealed root. Never infer the parent from a name or a provider URL.
export function namedFile(row: unknown, tid: string, args: Record<string, unknown>, root: string | undefined) {
  const { driveId, driveItemId: parentId } = args;
  if (!object(row) || Object.hasOwn(row, "value") || !object(row.parentReference) ||
      typeof driveId !== "string" || typeof parentId !== "string" ||
      row.parentReference.path !== "/drives/" + driveId + "/root:") throw new GraphError("provider_error");
  const expected = { driveId, parentId };
  const realm = fileRealm(row, tid, expected);
  const file = fileEvidence(row, tid, expected);
  if (!realm || !file || root !== rootDigest(realm, driveId, parentId)) throw new GraphError("provider_error");
  return { file };
}

export function checkNamedFile(row: unknown, tid: string, args: Record<string, unknown>, stamp?: FileStamp) {
  const { driveId, driveItemId } = args;
  if (!stamp || typeof driveId !== "string" || !object(row) || Object.hasOwn(row, "value") || row.id !== driveItemId ||
      !object(row.parentReference) || row.parentReference.path !== "/drives/" + driveId + "/root:" ||
      fileEvidence(row, tid, stamp.parentId ? { driveId, parentId: stamp.parentId } : undefined)?.digest !== stamp.digest) {
    throw new GraphError("provider_error");
  }
}

function localEntry(row: Record<string, unknown>, parent: Record<string, unknown>) {
  return parent.id !== row.id && parent.shareId == null && (parent.driveType == null || parent.driveType === "business") &&
    ["root", "remoteItem", "shared", "deleted", "malware", "pendingOperations", "specialFolder", "bundle",
      "package", "audio", "video", "image", "photo", "@odata.nextLink", "@odata.deltaLink"].every(key => row[key] == null);
}

// Breadcrumbs corroborate location only. Never use a returned path to make a request.
export function folderName(value: unknown): value is string {
  return typeof value === "string" && value.length > 0 && value.length <= 255 && value === value.trim() &&
    !value.endsWith(".") && !/[/\\%:?#\p{Cc}\p{Cs}]/u.test(value);
}

export function breadcrumb(path: unknown, driveId: string): string[] | undefined {
  const root = "/drives/" + driveId + "/root:";
  if (path === root) return [];
  if (typeof path !== "string" || path.length > 4096 || !path.startsWith(root + "/")) return;
  try {
    const parts = path.slice(root.length + 1).split("/").map(decodeURIComponent);
    if (parts.every(folderName)) return parts;
  } catch { return; }
}

// An implicit-drive URL must resolve to the selected folder in its original
// realm and at the authenticated breadcrumb before and after listing children.
export function matchesDirectory(row: Record<string, unknown>, tid: string, driveId: string, digest?: string) {
  const parent = row.parentReference;
  if (!object(parent) || typeof parent.id !== "string" || !localEntry(row, parent) ||
      !object(row.folder) || row.file != null || !folderName(row.name)) return false;
  const realm = fileRealm(row, tid, { driveId, parentId: parent.id });
  const path = breadcrumb(parent.path, driveId);
  return !!realm && !!path && digest === directoryDigest(realm, driveId, row.id, [...path, row.name]);
}

function directoryDigest(realm: NonNullable<ReturnType<typeof fileRealm>>, driveId: string, id: unknown, names: string[]) {
  return createHash("sha256").update(JSON.stringify([realm, driveId, id, names])).digest("base64url");
}

// Only authenticated root/children may establish a root parent. A nested
// listing must corroborate the sealed folder, including its realm and path.
export function listedEvidence(row: unknown, tid: string, driveId: string, folder?: { id: unknown; digest?: string }) {
  if (!object(row) || !object(row.parentReference) || !localEntry(row, row.parentReference)) return;
  const parent = row.parentReference;
  const bare = guid(parent.siteId);
  if (!bare && !object(row.folder)) return { file: fileEvidence(row, tid) };
  const parentId = folder ? folder.id : parent.id;
  if (typeof parentId !== "string") return;
  const expected = { driveId, parentId };
  const realm = fileRealm(row, tid, expected);
  const parts = breadcrumb(parent.path, driveId);
  if (!realm || !parts || !identifiers.driveItemId.safeParse(row.id).success) return;
  if (folder ? !parts.length || folder.digest !== directoryDigest(realm, driveId, parentId, parts) : parts.length !== 0) return;
  if (parts.length && parent.name != null && parent.name !== parts.at(-1)) return;
  if (object(row.folder) && row.file == null && folderName(row.name)) {
    return { directory: directoryDigest(realm, driveId, row.id, [...parts, row.name]) };
  }
  return { file: fileEvidence(row, tid, expected) };
}

// A metadata listing can include folders and other workloads. Only an exact
// classification receives a content proof. Store no names, URLs or raw tags.
export function fileEvidence(row: unknown, tid: string, expected?: VerifiedParent): FileStamp | undefined {
  if (!object(row) || !object(row.file) || !object(row.parentReference) || !object(row.sharepointIds) ||
      !localEntry(row, row.parentReference) || row.folder != null ||
      typeof row.name !== "string" || !/^[^./\\\p{Cc}\p{Cs}]{1,255}\.[a-zA-Z]{3,4}$/u.test(row.name) ||
      !identifiers.driveItemId.safeParse(row.id).success || !identifiers.driveId.safeParse(row.parentReference.driveId).success ||
      !identifiers.driveItemId.safeParse(row.parentReference.id).success ||
      !version.safeParse(row.eTag).success || !version.safeParse(row.cTag).success ||
      typeof row.size !== "number" || !Number.isSafeInteger(row.size) || row.size <= 0) return;
  const realm = fileRealm(row, tid, expected);
  if (!realm) return;
  const { siteId: site, webId: web, listId: list } = realm;
  const parent = row.parentReference;
  const ext = row.name.split(".")[1]?.toLowerCase();
  const kind = ext === "txt" ? "text" : ext === "docx" || ext === "pptx" || ext === "xlsx" ? ext : undefined;
  if (!kind || row.file.mimeType !== types[kind]) return;
  const pinned = expected && guid(parent.siteId);
  const digest = createHash("sha256").update(JSON.stringify([tid, site, web, list, parent.siteId, parent.driveId,
    parent.id, row.id, row.name, row.size, row.file.mimeType, row.eTag, row.cTag, ...(pinned ? [parent.path] : [])])).digest("base64url");
  return { kind, size: row.size, digest, ...(pinned ? { parentId: expected.parentId } : {}) };
}
