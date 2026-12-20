import { z } from "zod";
import type { ReadSpec } from "./contracts.ts";
import { GraphError, object } from "./mail.ts";
import { identifiers } from "./projection.ts";

export const searchSegment = "search(q='{q}')";
export const driveQuery = z.string().min(1).max(256).regex(/^[\p{L}\p{M}\p{N} ._'-]+$/u)
  .regex(/[\p{L}\p{N}]/u).refine(q => q === q.normalize("NFKC") && q === q.trim());

export function driveLiteral(q: unknown) {
  if (typeof q !== "string") throw new GraphError("invalid_arguments");
  // Escape inside the OData string first, then encode only the literal data.
  return encodeURIComponent(q.replaceAll("'", "''")).replaceAll("'", "%27");
}

export function validateDriveSearch(spec: Extract<ReadSpec, { method: "GET" }>) {
  const drive = spec.consumes?.driveId;
  const { file, folder, id, name, size } = spec.fields;
  if (spec.driveSearch !== true || spec.version !== "v1.0" || spec.op !== "files.drive.root.search" ||
      spec.path !== "/drives/{drive-id}/root/" + searchSegment || spec.documentation !== "driveitem-search" ||
      spec.operationId !== "v1.0:api/driveitem-search.md#GET /drives/{}/root/search(q='{}')" ||
      spec.scope !== "Files.Read" || spec.paging !== "page" || spec.pagingKey !== "$skipToken" ||
      spec.filter || spec.skipTop || spec.skipSelect || !spec.localItem || spec.produces ||
      spec.args?.q !== "text" || spec.ids?.["drive-id"] !== "driveId" ||
      spec.matchArgs?.["parentReference.driveId"] !== "driveId" || Object.keys(spec.matchArgs).length !== 1 ||
      drive?.kind !== "files.drive" || drive.from.length !== 1 || drive.from[0] !== "files.drives.list" ||
      drive.global || drive.parents?.length || id !== "driveItemId" || name !== "string" || size !== "number" ||
      Object.keys(spec.fields).length !== 5 || JSON.stringify(file) !== '{"nullable":{"mimeType":"string"}}' ||
      JSON.stringify(folder) !== '{"nullable":{"childCount":"number"}}') throw new Error("Invalid drive search");
}

export function checkDriveHit(row: unknown) {
  if (!object(row) || !object(row.parentReference) || !identifiers.driveItemId.safeParse(row.parentReference.id).success ||
      (row.folder === null) === (row.file === null)) throw new GraphError("provider_error");
}
