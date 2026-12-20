import { createHash } from "node:crypto";
import { z } from "zod";
import { object } from "./mail.ts";
import { documentMime } from "./documents.ts";
import { identifiers } from "./projection.ts";

export const fileChecks = ["id", "name", "size", "file", "folder", "package", "remoteItem", "parentReference",
  "sharepointIds", "eTag", "cTag", "audio", "video", "image", "photo"] as const;
export const rootChecks = ["root", ...fileChecks, "shared", "deleted", "malware", "pendingOperations",
  "specialFolder", "bundle"] as const;
export const fileStamp = z.strictObject({
  kind: z.enum(["text", "docx", "xlsx", "pptx"]), size: z.int().positive(),
  digest: z.string().regex(/^[a-zA-Z0-9_-]{43}$/),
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

// An explicitly selected root is a destination for fail-on-conflict creation
// only. No root ETag can authorize a replacement or stand in for a file tag.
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
  return createHash("sha256").update(JSON.stringify([realm, driveId, row.id])).digest("base64url");
}

// A metadata listing can include folders and other workloads. Only an exact
// classification receives a content proof. Store no names, URLs or raw tags.
export function fileEvidence(row: unknown, tid: string, expected?: VerifiedParent): FileStamp | undefined {
  if (!object(row) || !object(row.file) || !object(row.parentReference) || !object(row.sharepointIds) ||
      ["remoteItem", "folder", "package", "audio", "video", "image", "photo"].some(key => row[key] != null) ||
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
  const digest = createHash("sha256").update(JSON.stringify([tid, site, web, list, parent.siteId, parent.driveId,
    parent.id, row.id, row.name, row.size, row.file.mimeType, row.eTag, row.cTag])).digest("base64url");
  return { kind, size: row.size, digest };
}
