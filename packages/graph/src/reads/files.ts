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

export const reads = Object.freeze([listDrives]);
