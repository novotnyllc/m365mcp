import { createHash } from "node:crypto";
import { z } from "zod";
import { object } from "./mail.ts";
import { identifiers } from "./projection.ts";

export const fileChecks = ["id", "name", "size", "file", "folder", "package", "remoteItem", "parentReference",
  "sharepointIds", "eTag", "cTag", "audio", "video", "image", "photo"] as const;
export const fileStamp = z.strictObject({
  kind: z.enum(["text", "docx", "xlsx", "pptx"]), size: z.int().positive(),
  digest: z.string().regex(/^[a-zA-Z0-9_-]{43}$/),
});
export type FileStamp = z.infer<typeof fileStamp>;

const types = {
  text: "text/plain",
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
};
const version = z.string().regex(/^[^\p{Cc}\p{Cs}]{1,512}$/u);
function guid(value: unknown) {
  const result = identifiers.guid.safeParse(value);
  return result.success ? result.data.toLowerCase() : undefined;
}

// A metadata listing can include folders and other workloads. Only an exact
// classification receives a content proof. Store no names, URLs or raw tags.
export function fileEvidence(row: unknown, tid: string): FileStamp | undefined {
  if (!object(row) || !object(row.file) || !object(row.parentReference) || !object(row.sharepointIds) ||
      ["remoteItem", "folder", "package", "audio", "video", "image", "photo"].some(key => row[key] != null) ||
      typeof row.name !== "string" || !/^[^./\\\p{Cc}\p{Cs}]{1,255}\.[a-zA-Z]{3,4}$/u.test(row.name) ||
      !identifiers.driveItemId.safeParse(row.id).success || !identifiers.driveId.safeParse(row.parentReference.driveId).success ||
      !identifiers.driveItemId.safeParse(row.parentReference.id).success ||
      !version.safeParse(row.eTag).success || !version.safeParse(row.cTag).success ||
      typeof row.size !== "number" || !Number.isSafeInteger(row.size) || row.size <= 0) return;
  const ids = row.sharepointIds;
  const site = guid(ids.siteId), web = guid(ids.webId), list = guid(ids.listId);
  if (!site || !web || !list || guid(ids.tenantId) !== tid.toLowerCase()) return;
  const parent = row.parentReference;
  if (parent.siteId != null) {
    const parsed = identifiers.siteId.safeParse(parent.siteId);
    if (!parsed.success) return;
    const [, collection, siteWeb] = parsed.data.toLowerCase().split(",");
    if (collection !== site || siteWeb !== web) return;
  }
  const ext = row.name.split(".")[1]?.toLowerCase();
  const kind = ext === "txt" ? "text" : ext === "docx" || ext === "pptx" || ext === "xlsx" ? ext : undefined;
  if (!kind || row.file.mimeType !== types[kind]) return;
  const digest = createHash("sha256").update(JSON.stringify([tid, site, web, list, parent.siteId, parent.driveId,
    parent.id, row.id, row.name, row.size, row.file.mimeType, row.eTag, row.cTag])).digest("base64url");
  return { kind, size: row.size, digest };
}
