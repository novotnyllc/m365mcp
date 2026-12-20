import { defineRead } from "../contracts.ts";

// Producer of the caller's own personal and business drives. Owner and driveType are checked before projection.
export const listDrives = defineRead({
  op: "files.drives.list", topic: "files.drives", source: "Files",
  label: { en: "List drives", es: "Ver unidades", ja: "ドライブを表示" },
  description: "List your personal and business drives.", terms: "drives files unidades ドライブ", example: {},
  revision: "1", scope: "Files.Read", target: "me", effect: "read",
  version: "v1.0", method: "GET", path: "/me/drives", operationId: "me.ListDrives", documentation: "drive-list",
  paging: "page", ownDrive: true, produces: { field: "id", kind: "files.drive" },
  fields: { id: "driveId", name: "string", driveType: "string" },
});

// Root children of a drive reached through the drive producer. The parent drive is bound by matchArgs and remoteItem is rejected.
export const rootChildren = defineRead({
  op: "files.drive.root.children.list", topic: "files.drive", source: "Files",
  label: { en: "List items in drive root", es: "Ver elementos de la raiz", ja: "ドライブのルートの項目を表示" },
  description: "List items at the root of a drive you can access.",
  terms: "root children files drive raiz archivos ルート 項目",
  example: { driveId: "b!ISJs1WRro0y0EWgkUYcktDa0mE8zSlFEqFzqRn70Zwp1CEtDEBZgQICPkRbil_5Z" },
  revision: "1", scope: "Files.Read", target: "drives", effect: "read",
  version: "v1.0", method: "GET", path: "/drives/{drive-id}/root/children",
  operationId: "v1.0:resources/onedrive.md#GET /drives/{}/root/children", documentation: "driveitem-list-children",
  paging: "page", args: { driveId: "driveId" }, ids: { "drive-id": "driveId" },
  consumes: { driveId: { kind: "files.drive", from: ["files.drives.list"] } },
  localItem: true, matchArgs: { "parentReference.driveId": "driveId" },
  produces: { field: "id", kind: "files.driveItem" },
  fields: { id: "driveItemId", name: "string", size: "number" },
});

export const reads = Object.freeze([listDrives, rootChildren]);
