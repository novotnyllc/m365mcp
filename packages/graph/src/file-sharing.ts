import { createHash } from "node:crypto";
import type { ReadSpec } from "./contracts.ts";
import { breadcrumb, fileRealm } from "./file-evidence.ts";
import { GraphError, object } from "./mail.ts";
import { identifiers } from "./projection.ts";

const item = "/drives/{drive-id}/items/{driveItem-id}";
const common = {
  topic: "files.sharing", source: "Files", method: "GET", target: "drives", effect: "read", scope: "Files.Read",
  revision: "1", args: { driveId: "driveId", driveItemId: "driveItemId" },
  ids: { "drive-id": "driveId", "driveItem-id": "driveItemId" },
} as const;
const driveId = { kind: "files.drive", from: ["files.drives.list"] } as const;
const status = {
  ...common, op: "files.sharing.status", version: "v1.0", path: item, operationId: "drives.GetItems",
  documentation: "driveitem-get", paging: "single", localItem: true, matchArgs: { "parentReference.driveId": "driveId" },
  consumes: { driveId, driveItemId: { kind: "files.driveItem",
    from: ["files.drive.root.children.list", "files.drive.item.children.list"], parents: ["driveId"] } },
  fields: { id: "driveItemId", sharedIndicator: "boolean" }, produces: { field: "id", kind: "files.sharing.item" },
} as const;
const roles = {
  ...common, op: "files.sharing.roles", version: "beta", path: item + "/permissions",
  operationId: "drives.items.ListPermissions", documentation: "driveitem-list-permissions", paging: "page", skipTop: true,
  consumes: { driveId, driveItemId: { kind: status.produces.kind, from: [status.op], parents: ["driveId"] } },
  fields: { roles: ["string"] },
} as const;
export function sharingSpecs() { return structuredClone([status, roles] as const); }

const select = ["id", "shared", "parentReference", "remoteItem", "sharepointIds", "eTag", "deleted", "malware", "pendingOperations"];
export const sharingSelect = Object.freeze(select);
const helper = { method: status.method, version: status.version, path: item, operationId: status.operationId,
  documentation: status.documentation, scope: status.scope, authority: status.op, select, consumer: roles.operationId, body: null };

export function sharingPolicy(spec: ReadSpec) {
  const pin = spec.op === status.op ? status : spec.op === roles.op ? roles : undefined;
  if (!pin && !spec.op.startsWith("files.sharing.") && spec.produces?.kind !== status.produces.kind &&
      !Object.values(spec.consumes ?? {}).some(rule => rule.kind === status.produces.kind) &&
      !/^\/drives\/[^/]+\/items\/[^/]+\/permissions(?:\/|$)/i.test(spec.path)) return;
  const { label: _label, description: _description, terms: _terms, example: _example, ...wire } = spec;
  if (!pin || Object.keys(pin).length !== Object.keys(wire).length ||
      Object.entries(pin).some(([k, value]) => JSON.stringify(Reflect.get(wire, k)) !== JSON.stringify(value))) {
    throw new Error("Invalid drive sharing contract");
  }
  return pin === status ? { status: true, select } : { status: false, select: ["roles"], helper };
}

type Row = Record<string, unknown>;

// The authenticated listing establishes location even for an already shared
// item. This seal never satisfies a file-content or workbook prerequisite.
export function sharingStamp(row: unknown, tid: string, oid: string, drive: unknown, listing?: { folder?: unknown }) {
  if (!object(row) || typeof drive !== "string" || !object(row.parentReference) ||
      !identifiers.driveItemId.safeParse(row.id).success || typeof row.eTag !== "string" || !row.eTag || row.eTag.length > 512 ||
      ["remoteItem", "deleted", "malware", "pendingOperations", "@removed", "@odata.nextLink", "@odata.deltaLink", "error", "value"]
        .some(key => row[key] != null)) return;
  const parent = row.parentReference;
  if (typeof parent.id !== "string" || parent.id === row.id || parent.shareId != null ||
      parent.driveType != null && parent.driveType !== "business") return;
  const realm = fileRealm(row, tid, { driveId: drive, parentId: parent.id });
  const path = breadcrumb(parent.path, drive);
  if (!realm || !path || listing && (listing.folder === undefined ? path.length !== 0 :
    !path.length || listing.folder !== parent.id)) return;
  if (row.shared != null) {
    if (!object(row.shared)) return;
    const owner = row.shared.owner;
    if (owner != null && (!object(owner) || !object(owner.user) || typeof owner.user.id !== "string" ||
        owner.user.id.toLowerCase() !== oid.toLowerCase())) return;
  }
  return createHash("sha256").update(JSON.stringify([realm, drive, parent.id, path, row.id, row.eTag, row.shared != null])).digest("base64url");
}

export function sharingRow(row: unknown, isStatus: boolean) {
  if (!object(row)) throw new GraphError("provider_error");
  if (isStatus) return { id: row.id, sharedIndicator: row.shared != null };
  if (row["@removed"] !== undefined || !Array.isArray(row.roles) || !row.roles.length || row.roles.length > 3 ||
      new Set(row.roles).size !== row.roles.length || !row.roles.every(role => ["read", "write", "owner"].includes(role))) {
    throw new GraphError("provider_error");
  }
  return { roles: row.roles };
}

export const sharingProbe = Object.freeze({
  async probe(args: Row, get: (url: string) => Promise<Row>) {
    const drive = identifiers.driveId.parse(args.driveId);
    const id = identifiers.driveItemId.parse(args.driveItemId);
    const url = new URL("https://graph.microsoft.com/v1.0/drives/" + encodeURIComponent(drive) + "/items/" + encodeURIComponent(id));
    url.searchParams.set("$select", select.join(","));
    const row = await get(url.href);
    const stamp = sharingStamp(row, String(args.tenant), String(args.subject), drive);
    if (!stamp || row.id !== id) throw new GraphError("unavailable");
    return stamp;
  },
  authority: status.op,
});
