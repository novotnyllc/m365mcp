import { createHmac } from "node:crypto";
import { folderName } from "./file-evidence.ts";
import { GraphError, object } from "./mail.ts";
import { identifiers } from "./projection.ts";

// Graph's next and delta tokens for drives use the same spelling. Only
// the enclosing response and the sealed cursor determine their role.
export function driveLink(value: unknown, first: URL, code: "invalid_cursor" | "provider_error") {
  const prefix = first.origin + first.pathname;
  if (first.origin !== "https://graph.microsoft.com" || !first.pathname.endsWith("/root/delta") ||
      typeof value !== "string" || value.length > 8192 || !value.startsWith(prefix) ||
      /[^!-~]/.test(value)) throw new GraphError(code);
  const suffix = value.slice(prefix.length);
  // The initial query is encoded in the token. A continuation cannot
  // introduce a new query, change API version or drop the root selector.
  const match = /^(?:\?token=([\w-]+={0,2})|\??\(token='([\w-]+={0,2})'\)|\(token=([\w-]+={0,2})\))$/.exec(suffix);
  const token = match?.[1] ?? match?.[2] ?? match?.[3];
  if (!token || /^latest$/i.test(token)) throw new GraphError(code);
  return value;
}

export const driveDeltaSelect = ["id", "name", "parentReference", "remoteItem", "deleted", "root"] as const;
export function driveDeltaRow(row: unknown, args: Record<string, unknown>, series?: string, driveType = "business") {
  if (!series || !object(row) || !identifiers.driveItemId.safeParse(row.id).success ||
      row.remoteItem != null || Object.hasOwn(row, "@removed") || row.error != null ||
      row["@odata.type"] != null && row["@odata.type"] !== "#microsoft.graph.driveItem") {
    throw new GraphError("provider_error");
  }
  const parent = row.parentReference;
  if (parent != null && (!object(parent) || parent.driveId !== args.driveId || parent.shareId != null ||
      parent.driveType != null && parent.driveType !== driveType)) throw new GraphError("unavailable");
  const removed = row.deleted != null;
  if (removed && !object(row.deleted) || row.root != null && (!object(row.root) || removed ||
      args.rootId != null && row.id !== args.rootId)) throw new GraphError("provider_error");
  // Business tombstones can omit the name. A deleted record never reveals
  // a historical name or issues an item selector, even if both were sent.
  if (!removed && !folderName(row.name)) throw new GraphError("provider_error");
  const marker = "change_" + createHmac("sha256", series).update(JSON.stringify([args.driveId, row.id])).digest("base64url");
  return { marker, removed, name: removed ? null : row.name };
}
