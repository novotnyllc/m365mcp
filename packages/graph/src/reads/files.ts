import { defineRead } from "../contracts.ts";

const drive = "b!ISJs1WRro0y0EWgkUYcktDa0mE8zSlFEqFzqRn70Zwp1CEtDEBZgQICPkRbil_5Z";
const fromItems = ["files.drive.root.children.list", "files.drive.item.children.list"];
const itemRefs = {
  driveId: { kind: "files.drive", from: ["files.drives.list"] },
  driveItemId: { kind: "files.driveItem", from: fromItems, parents: ["driveId"] },
};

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
  example: { driveId: drive },
  revision: "1", scope: "Files.Read", target: "drives", effect: "read",
  version: "v1.0", method: "GET", path: "/drives/{drive-id}/root/children",
  operationId: "v1.0:resources/onedrive.md#GET /drives/{}/root/children", documentation: "driveitem-list-children",
  paging: "page", args: { driveId: "driveId" }, ids: { "drive-id": "driveId" },
  consumes: { driveId: itemRefs.driveId },
  localItem: true, matchArgs: { "parentReference.driveId": "driveId" }, workbookEvidence: true,
  produces: { field: "id", kind: "files.driveItem" },
  fields: { id: "driveItemId", name: "string", size: "number" },
});

// One drive item in a drive reached through the drive producer and a driveItem producer.
export const itemGet = defineRead({
  op: "files.drive.item.get", topic: "files.drive", source: "Files",
  label: { en: "Get drive item", es: "Ver elemento de unidad", ja: "ドライブ項目を表示" },
  description: "Get one item in a drive you can access.",
  terms: "item file folder archivo elemento 項目 ファイル",
  example: { driveId: drive, driveItemId: "01ABCDEF" },
  revision: "1", scope: "Files.Read", target: "drives", effect: "read",
  version: "v1.0", method: "GET", path: "/drives/{drive-id}/items/{driveItem-id}",
  operationId: "drives.GetItems", documentation: "driveitem-get",
  paging: "single", args: { driveId: "driveId", driveItemId: "driveItemId" },
  ids: { "drive-id": "driveId", "driveItem-id": "driveItemId" },
  consumes: itemRefs,
  localItem: true, matchArgs: { "parentReference.driveId": "driveId" },
  fields: { id: "driveItemId", name: "string", size: "number" },
});

// Children of one drive item. Parent drive and parent item are bound by matchArgs.
export const itemChildren = defineRead({
  op: "files.drive.item.children.list", topic: "files.drive", source: "Files",
  label: { en: "List items in folder", es: "Ver elementos de carpeta", ja: "フォルダーの項目を表示" },
  description: "List items in a folder you can access.",
  terms: "children folder files carpeta archivos フォルダー 項目",
  example: { driveId: drive, driveItemId: "01ABCDEF" },
  revision: "1", scope: "Files.Read", target: "drives", effect: "read",
  version: "v1.0", method: "GET", path: "/drives/{drive-id}/items/{driveItem-id}/children",
  operationId: "drives.items.ListChildren", documentation: "driveitem-list-children",
  paging: "page", args: { driveId: "driveId", driveItemId: "driveItemId" },
  ids: { "drive-id": "driveId", "driveItem-id": "driveItemId" },
  consumes: itemRefs,
  localItem: true, matchArgs: { "parentReference.driveId": "driveId", "parentReference.id": "driveItemId" }, workbookEvidence: true,
  produces: { field: "id", kind: "files.driveItem" },
  fields: { id: "driveItemId", name: "string", size: "number" },
});

// Version list of one drive item. Versions carry no parentReference, so the parent item binding is the consumer chain.
export const itemVersions = defineRead({
  op: "files.drive.item.versions.list", topic: "files.drive", source: "Files",
  label: { en: "List item versions", es: "Ver versiones del elemento", ja: "項目のバージョンを表示" },
  description: "List earlier versions of a file you can access.",
  terms: "versions history archivo versiones バージョン",
  example: { driveId: drive, driveItemId: "01ABCDEF" },
  revision: "1", scope: "Files.Read", target: "drives", effect: "read",
  version: "v1.0", method: "GET", path: "/drives/{drive-id}/items/{driveItem-id}/versions",
  operationId: "drives.items.ListVersions", documentation: "driveitem-list-versions",
  paging: "page", args: { driveId: "driveId", driveItemId: "driveItemId" },
  ids: { "drive-id": "driveId", "driveItem-id": "driveItemId" },
  consumes: itemRefs,
  fields: { id: "id", size: "number" },
});

// itemVersions is kept as a candidate: version ids such as 2.0 are rejected by the shared id grammar, see the work log.
export const reads = Object.freeze([listDrives, rootChildren, itemGet, itemChildren]);
