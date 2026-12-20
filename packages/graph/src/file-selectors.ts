import type { ReadSpec } from "./contracts.ts";
import { searchSegment } from "./drive-search.ts";
import { breadcrumb, folderName } from "./file-evidence.ts";
import { GraphError, object } from "./mail.ts";
import { identifiers } from "./projection.ts";
import { exactRootName } from "./root-name.ts";

type Template = Pick<ReadSpec, "path" | "op" | "args">;
export type Lookup = "search" | "byName";

// Use the same protected default-drive selection as the change feed. No
// search result or path match issues a selector usable for a later request.
export function lookups<T extends Template>(feed: T) {
  if (!feed.path.endsWith("/root/delta") || !feed.op.endsWith(".delta")) throw new Error("Invalid default drive");
  return (["search", "byName"] as const).map(lookup => {
    const search = lookup === "search";
    const path = feed.path.slice(0, -6) + (search ? "/" + searchSegment : ":/{item-path}");
    const documentation = search ? "driveitem-search" : "driveitem-get";
    return {
      ...feed, op: feed.op.slice(0, -5) + lookup, path, documentation,
      operationId: "beta:api/" + documentation + ".md#GET " + path.replace(/\{[\w-]+\}/g, "{}"),
      paging: search ? "page" : "single", ...(search && { pagingKey: "$skipToken" as const }),
      args: { ...feed.args, [search ? "q" : "name"]: "text" as const },
      fields: { name: "string", size: "number" },
    } as const;
  });
}

export const lookupSelect = ["name", "size", "id", "parentReference", "sharepointIds", "folder", "file",
  "remoteItem", "deleted", "malware", "pendingOperations", "package", "root", "bundle", "specialFolder"] as const;

export function checkLookup(lookup: Lookup, row: unknown, args: Record<string, unknown>) {
  if (!object(row) || !object(row.parentReference) || !folderName(row.name) ||
      !identifiers.driveItemId.safeParse(row.id).success || !Number.isSafeInteger(row.size) || Number(row.size) < 0 ||
      ["root", "remoteItem", "deleted", "malware", "pendingOperations", "package", "bundle", "specialFolder",
        "value", "@removed", "error", "@odata.nextLink", "@odata.deltaLink"].some(k => row[k] != null)) {
    throw new GraphError("provider_error");
  }
  const parent = row.parentReference;
  const path = breadcrumb(parent.path, String(args.driveId));
  if (!path || !identifiers.driveItemId.safeParse(parent.id).success || row.id === parent.id ||
      parent.driveId !== args.driveId || parent.shareId != null ||
      (object(row.folder) ? row.file != null : row.folder != null || !object(row.file)) ||
      lookup === "byName" && (path.length || !exactRootName(row, args.name) || !object(row.file))) {
    throw new GraphError("provider_error");
  }
  return { parent, path };
}

type Item = Pick<ReadSpec, "path" | "topic" | "target" | "args" | "ids" | "consumes" | "op">;
export function roleSelectors<T extends Item>(parent: T) {
  const prefix = parent.op.slice(0, parent.op.lastIndexOf(".") + 1);
  const path = parent.path + "/permissions";
  const point = path + "/{permission-id}";
  const key = prefix + "permission";
  const fields = { id: "id", roles: ["string"] } as const;
  const parents = Object.keys(parent.consumes ?? {});
  const list = { ...parent, op: prefix + "roles", path, fields, paging: "page", skipTop: true,
    operationId: "beta:api/driveitem-list-permissions.md#GET " + path.replace(/\{[\w-]+\}/g, "{}"),
    documentation: "driveitem-list-permissions", produces: { field: "id", kind: key } } as const;
  const one = { ...parent, op: key, path: point, fields, paging: "single",
    operationId: "beta:api/permission-get.md#GET " + point.replace(/\{[\w-]+\}/g, "{}"),
    documentation: "permission-get", args: { ...parent.args, permissionId: "id" as const },
    ids: { ...parent.ids, "permission-id": "permissionId" },
    consumes: { ...parent.consumes, permissionId: { kind: key, parents, from: [list.op] } } } as const;
  return [list, one] as const;
}
