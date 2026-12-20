import type { Resolution, SiblingProof } from "../resolution.ts";

// Detached from the area registry. A new sharing right must be reviewed
// independently of the existing metadata read on the same item.
const path = "/drives/{drive-id}/items/{driveItem-id}";
const common = { method: "GET", effect: "read", scope: "Files.Read", target: "drives" } as const;
const slots = { args: { driveId: "driveId", driveItemId: "driveItemId" },
  ids: { "drive-id": "driveId", "driveItem-id": "driveItemId" } };
const driveId = { kind: "files.drive", from: ["files.drives.list"] };
const select = ["id", "shared", "parentReference", "remoteItem", "sharepointIds", "eTag", "deleted", "malware", "pendingOperations"];
const status = "files.sharing.status", roles = "files.sharing.roles";
export const sharingStatus: SiblingProof = {
  ...common, sourceId: "v1.0:drives.GetItems", version: "v1.0", kind: "selected", path,
  transportId: status, authority: status, documentation: "driveitem-get", paging: "single",
  projection: JSON.stringify({ id: "driveItemId", sharedIndicator: "boolean" }),
  preconditions: JSON.stringify({ ...slots, produces: { field: "id", kind: "files.sharing.item" },
    consumes: { driveId, driveItemId: { kind: "files.driveItem",
      from: ["files.drive.root.children.list", "files.drive.item.children.list"], parents: ["driveId"] } },
    sharingSelect: select, localItem: true, matchArgs: { "parentReference.driveId": "driveId" } }),
  reason: "Check the shared facet on the verified owner-drive item. A missing marker cannot establish privacy.",
};
export const sharingRoles: SiblingProof = {
  ...common, sourceId: "beta:drives.items.ListPermissions", version: "beta", kind: "selected", path: path + "/permissions",
  transportId: roles, authority: roles, documentation: "driveitem-list-permissions", paging: "page",
  projection: JSON.stringify({ roles: ["string"] }),
  preconditions: JSON.stringify({ ...slots,
    consumes: { driveId, driveItemId: { kind: "files.sharing.item", from: [status], parents: ["driveId"] } },
    sharingSelect: ["roles"], sharingHelper: { method: "GET", version: "v1.0", path, operationId: "drives.GetItems",
      documentation: "driveitem-get", scope: "Files.Read", authority: status, select, consumer: "drives.items.ListPermissions",
      body: null }, skipTop: true }),
  reason: "List only roles visible to this caller. Recheck owner-drive item identity before and after each page.",
};
export const sharingAlternate: Exclude<Resolution, { kind: "excluded" }> = {
  ...sharingRoles, sourceId: "v1.0:drives.items.ListPermissions", version: "v1.0", kind: "alternate",
  reason: "Both versions document the same roles field and Files.Read. Keep the beta request without automatic fallback.",
};
