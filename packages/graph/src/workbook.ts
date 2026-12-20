import { createHash } from "node:crypto";
import { object } from "./mail.ts";
import { identifiers } from "./projection.ts";

const mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
export const workbookFields = ["id", "name", "file", "folder", "remoteItem", "parentReference", "eTag"] as const;

// Issued only for a local, versioned file. The reference carries no name, MIME,
// folder ID or version in the clear. Other file types remain ordinary Files items.
export function workbookDigest(row: unknown) {
  if (!object(row) || row.remoteItem != null || row.folder != null || !object(row.file) ||
      row.file.mimeType !== mime || typeof row.name !== "string" ||
      !/^[^/\\\p{Cc}\p{Cs}]{1,255}\.xlsx$/iu.test(row.name) ||
      typeof row.eTag !== "string" || !/^[^\p{Cc}\p{Cs}]{1,512}$/u.test(row.eTag) ||
      !identifiers.driveItemId.safeParse(row.id).success || !object(row.parentReference) ||
      !identifiers.driveId.safeParse(row.parentReference.driveId).success ||
      !identifiers.driveItemId.safeParse(row.parentReference.id).success) return;
  return createHash("sha256").update(JSON.stringify([row.parentReference.driveId, row.parentReference.id,
    row.id, row.name, row.eTag])).digest("base64url");
}
