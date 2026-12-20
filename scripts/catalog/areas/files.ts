import { selectorProofs } from "./file-selectors.proofs.ts";
import { ownerProofs, ownerAlternates, metricProofs } from "./file-owner.proofs.ts";
import { defaultProofs, navigationProofs } from "../resolution-libraries.ts";
import type { Area, Family, Source } from "../families.ts";
import { libraryChildren, locationResolutions } from "./file-locations.proofs.ts";
import { sharingAlternate, sharingRoles, sharingStatus } from "./file-sharing.proofs.ts";
import { homeResolutions } from "./files-home.proofs.ts";

type Method = "GET" | "POST" | "PUT" | "PATCH" | "DELETE";
type Action = { task: string; effect: string };
type Entry = Partial<Record<Method, Action>>;
type Owner = { match: RegExp; target: string; collection?: boolean; storage?: boolean; review?: string };
type Parsed = { owner: Owner; group: string; surface: string; method: Method; member?: boolean };

const METHODS: readonly Method[] = ["GET", "POST", "PUT", "PATCH", "DELETE"];
const PLACEHOLDER = /^\{[^}]*\}$/;
const STORAGE_REVIEW = "SharePoint Embedded file storage surface; actor, tenant, and permission requirements are not verified in the pinned data";

// Owner selectors stay distinct so own, other-user, group, site, drive-id, and sharing-token targets never merge.
const OWNERS: readonly Owner[] = [
  { match: /^\/me\/drives(?=\/|$)/, target: "signed-in user drives collection", collection: true },
  { match: /^\/me\/drive(?=\/|$)/, target: "signed-in user drive" },
  { match: /^\/users\/\{[^}]*\}\/drives(?=\/|$)/, target: "user drives collection by user id", collection: true },
  { match: /^\/users\/\{[^}]*\}\/drive(?=\/|$)/, target: "user drive by user id" },
  { match: /^\/groups\/\{[^}]*\}\/sites\/\{[^}]*\}\/lists\/\{[^}]*\}\/drive(?=\/|$)/, target: "list-backed drive under group site and list ids" },
  { match: /^\/groups\/\{[^}]*\}\/sites\/\{[^}]*\}\/getByPath\/drives(?=\/|$)/, target: "site drives collection under group by path", collection: true },
  { match: /^\/groups\/\{[^}]*\}\/sites\/\{[^}]*\}\/getByPath\/drive(?=\/|$)/, target: "site drive under group by path" },
  { match: /^\/groups\/\{[^}]*\}\/sites\/\{[^}]*\}\/drives(?=\/|$)/, target: "site drives collection under group", collection: true },
  { match: /^\/groups\/\{[^}]*\}\/sites\/\{[^}]*\}\/drive(?=\/|$)/, target: "site drive under group" },
  { match: /^\/groups\/\{[^}]*\}\/drives(?=\/|$)/, target: "group drives collection by group id", collection: true },
  { match: /^\/groups\/\{[^}]*\}\/drive(?=\/|$)/, target: "group drive by group id" },
  { match: /^\/sites\/\{[^}]*\}\/lists\/\{[^}]*\}\/drive(?=\/|$)/, target: "list-backed drive by site and list ids" },
  { match: /^\/sites\/\{[^}]*\}\/getByPath\/drives(?=\/|$)/, target: "site drives collection by path", collection: true },
  { match: /^\/sites\/\{[^}]*\}\/getByPath\/drive(?=\/|$)/, target: "site drive by path" },
  { match: /^\/sites\/\{[^}]*\}\/drives(?=\/|$)/, target: "site drives collection by site id", collection: true },
  { match: /^\/sites\/\{[^}]*\}\/drive(?=\/|$)/, target: "site document library drive by site id" },
  { match: /^\/drives\/\{[^}]*\}(?=\/|$)/, target: "drive by drive id" },
  { match: /^\/drives(?=\/|$)/, target: "drives collection without owner selector", collection: true, review: "drive listing has no owner selector in the pinned path; audience and scope are unverified" },
  { match: /^\/drive(?=\/|$)/, target: "unqualified drive path", review: "pinned path has no owner or drive selector; the default drive is not verified" },
  { match: /^\/shares\/\{[^}]*\}(?=\/|$)/, target: "shared item by sharing token" },
  { match: /^\/shares(?=\/|$)/, target: "shares collection", collection: true, review: "shares collection has no sharing token; actor and audience are unverified" },
  { match: /^\/storage\/fileStorage(?=\/|$)/, target: "file storage container surface", storage: true, review: STORAGE_REVIEW },
];

// Keyword segments map to a group. Most keywords name their own group.
const ALIAS: Readonly<Record<string, string>> = {
  $count: "count", allTime: "analyticsWindow", lastSevenDays: "analyticsWindow", getActivitiesByInterval: "activitiesByInterval",
  itemActivityStats: "activityStats", listItem: "linkedListItem", driveItem: "linkedDriveItem", drive: "linkedDrive",
  site: "linkedSite", base: "contentTypeBase", baseTypes: "contentTypeBaseTypes", root: "root",
};

// A reference segment ({id}) takes the group of the collection it belongs to.
const REF: Readonly<Record<string, string>> = {
  items: "item", root: "item", children: "item", special: "item", following: "item", bundles: "bundle",
  versions: "version", permissions: "permission", thumbnails: "thumbnailSet", subscriptions: "subscription",
  columns: "column", columnLinks: "columnLink", contentTypes: "contentType", baseTypes: "contentTypeBaseType", columnPositions: "columnPosition", documentSetVersions: "documentSetVersion",
  activities: "activity", itemActivityStats: "activityStat", operations: "operation", extensions: "extension",
};

const ops = (...list: readonly [Method, string, string][]): Entry => {
  const out: Entry = {};
  for (const [method, task, effect] of list) out[method] = { task, effect };
  return out;
};
const crud = (noun: string): Entry => ops(["GET", "read " + noun, "read"], ["PATCH", "update " + noun, "update"], ["DELETE", "delete " + noun, "delete"]);

const GROUPS: Readonly<Record<string, Entry>> = {
  driveCollection: ops(["GET", "list drives", "read"], ["POST", "create drive", "create"]),
  drive: crud("drive"),
  item: crud("drive item"),
  bundle: crud("bundle"),
  bundles: ops(["GET", "list bundles", "read"], ["POST", "create bundle", "create"]),
  children: ops(["GET", "list child items", "read"], ["POST", "create child item", "create"]),
  count: ops(["GET", "count collection members", "read"]),
  content: ops(["GET", "download file content by redirect", "read"], ["PUT", "overwrite file content", "overwrite"], ["DELETE", "delete file content", "delete"]),
  versionContent: ops(["GET", "download file version content by redirect", "read"], ["PUT", "overwrite file version content", "overwrite"], ["DELETE", "delete file version content", "delete"]),
  contentStream: ops(["GET", "download file content stream", "read"], ["PUT", "overwrite file content stream", "overwrite"], ["DELETE", "delete file content stream", "delete"]),
  copy: ops(["POST", "copy item", "create"]),
  copyToDefaultContentLocation: ops(["POST", "copy content type to default content location", "create"]),
  createLink: ops(["POST", "create sharing link", "share"]),
  createUploadSession: ops(["POST", "create upload session", "transfer"]),
  delta: ops(["GET", "read delta changes", "read"]),
  discardCheckout: ops(["POST", "discard checkout", "unlock"]),
  checkin: ops(["POST", "check in item", "unlock"]),
  checkout: ops(["POST", "check out item", "lock"]),
  invite: ops(["POST", "send sharing invitation", "send"]),
  permissions: ops(["GET", "list sharing permissions", "read"], ["POST", "create sharing permission", "grant"]),
  permission: crud("sharing permission"),
  grant: ops(["POST", "grant sharing permission", "grant"]),
  revokeGrants: ops(["POST", "revoke sharing grants", "revoke"]),
  preview: ops(["POST", "create embeddable preview", "read"]),
  restore: ops(["POST", "restore item from recycle bin", "restore"]),
  restoreVersion: ops(["POST", "restore item version over current content", "overwrite"]),
  permanentDelete: ops(["POST", "permanently delete item", "permanent delete"]),
  retentionLabel: ops(["GET", "read retention label", "read"], ["PATCH", "update retention label", "update"], ["DELETE", "remove retention label", "delete"]),
  search: ops(["GET", "search items", "read"]),
  thumbnails: ops(["GET", "list thumbnail sets", "read"], ["POST", "create thumbnail set", "create"]),
  thumbnailSet: crud("thumbnail set"),
  versions: ops(["GET", "list item versions", "read"], ["POST", "create item version", "create"]),
  version: crud("item version"),
  follow: ops(["POST", "follow item", "follow"]),
  unfollow: ops(["POST", "unfollow item", "unfollow"]),
  following: ops(["GET", "list followed items", "read"]),
  recent: ops(["GET", "list recent items", "read"]),
  sharedWithMe: ops(["GET", "list items shared with me", "read"]),
  special: ops(["GET", "read special folder", "read"]),
  assignSensitivityLabel: ops(["POST", "assign sensitivity label", "label"]),
  extractSensitivityLabels: ops(["POST", "extract sensitivity labels", "read"]),
  archive: ops(["POST", "archive drive", "update"]),
  unarchive: ops(["POST", "unarchive drive", "update"]),
  extensions: ops(["GET", "list drive extensions", "read"], ["POST", "create drive extension", "create"]),
  trendingAround: ops(["GET", "list trending items around a user", "read"]),
  socketIo: ops(["GET", "open drive change socket", "notify"]),
  getVapidPublicKey: ops(["GET", "read notification public key", "notify"]),
  reauthorize: ops(["POST", "reauthorize subscription", "notify"]),
  subscriptions: ops(["GET", "list subscriptions", "read"], ["POST", "create subscription", "notify"]),
  subscription: crud("subscription"),
  activities: ops(["GET", "list item activities", "read"], ["POST", "create item activity", "create"]),
  activity: crud("item activity"),
  activityStats: ops(["GET", "list item activity statistics", "read"], ["POST", "create item activity statistic", "create"]),
  activityStat: crud("item activity statistic"),
  columnPosition: ops(["GET", "read content type column position", "read"]),
  contentTypeBaseType: ops(["GET", "read content type base type", "read"]),
  extension: crud("drive item extension"),
  activitiesByInterval: ops(["GET", "read item activities by interval", "read"]),
  analytics: ops(["GET", "read item analytics", "read"], ["PATCH", "update item analytics", "update"], ["DELETE", "delete item analytics", "delete"]),
  analyticsWindow: ops(["GET", "read item analytics for a window", "read"]),
  linkedDrive: ops(["GET", "read linked drive", "read"]),
  linkedDriveItem: ops(["GET", "read linked drive item", "read"]),
  linkedListItem: ops(["GET", "read linked list item", "read"]),
  linkedSite: ops(["GET", "read linked site", "read"]),
  list: ops(["GET", "read SharePoint list", "read"], ["PATCH", "update SharePoint list", "update"], ["DELETE", "delete SharePoint list", "delete"]),
  items: ops(["GET", "list items", "read"], ["POST", "create item", "create"]),
  root: ops(["GET", "read root item", "read"]),
  operations: ops(["GET", "list long-running operations", "read"], ["POST", "create long-running operation", "create"]),
  operation: crud("long-running operation"),
  fields: ops(["GET", "read list item fields", "read"], ["PATCH", "update list item fields", "update"], ["DELETE", "delete list item fields", "delete"]),
  columns: ops(["GET", "list list columns", "read"], ["POST", "create list column", "create"]),
  column: crud("list column"),
  sourceColumn: ops(["GET", "read source column", "read"]),
  columnLinks: ops(["GET", "list content type column links", "read"], ["POST", "create content type column link", "create"]),
  columnLink: crud("content type column link"),
  columnPositions: ops(["GET", "list content type column positions", "read"]),
  contentTypes: ops(["GET", "list content types", "read"], ["POST", "create content type", "create"]),
  contentType: crud("content type"),
  contentTypeBase: ops(["GET", "read content type base", "read"]),
  contentTypeBaseTypes: ops(["GET", "list content type base types", "read"]),
  associateWithHubSites: ops(["POST", "associate content type with hub sites", "share"]),
  publish: ops(["POST", "publish content type", "publish"]),
  unpublish: ops(["POST", "unpublish content type", "unpublish"]),
  isPublished: ops(["GET", "read content type publish state", "read"]),
  addCopy: ops(["POST", "add content type copy", "create"]),
  addCopyFromContentTypeHub: ops(["POST", "add content type copy from hub", "create"]),
  getCompatibleHubContentTypes: ops(["GET", "list compatible hub content types", "read"]),
  documentSetVersions: ops(["GET", "list document set versions", "read"], ["POST", "create document set version", "create"]),
  documentSetVersion: crud("document set version"),
  mailboxSettings: ops(["GET", "read user mailbox settings", "read"], ["PATCH", "update user mailbox settings", "update"]),
  createdByUser: ops(["GET", "read creating user identity", "read"]),
  lastModifiedByUser: ops(["GET", "read last modifying user identity", "read"]),
  serviceProvisioningErrors: ops(["GET", "read provisioning errors", "read"]),
  validatePermission: ops(["POST", "validate sharing permission", "read"]),
  lock: ops(["POST", "lock drive", "lock"]),
  releaseLock: ops(["POST", "release drive lock", "unlock"]),
};

const STORAGE: Readonly<Record<string, Entry>> = {
  "fs:root": ops(["GET", "read file storage root", "read"], ["PATCH", "update file storage root", "update"], ["DELETE", "delete file storage root", "delete"]),
  "fs:containerTypeRegistrations": ops(["GET", "list file storage container type registrations", "read"], ["POST", "create file storage container type registration", "create"]),
  "fs:applicationPermissionGrants": ops(["GET", "list file storage application permission grants", "read"], ["POST", "create file storage application permission grant", "grant"]),
  "fs:containerTypes": ops(["GET", "list file storage container types", "read"], ["POST", "create file storage container type", "create"]),
  "fs:permissions": ops(["GET", "list file storage permissions", "read"], ["POST", "create file storage permission", "grant"], ["PATCH", "update file storage permission", "update"], ["DELETE", "revoke file storage permission", "revoke"]),
  "fs:grant": ops(["POST", "grant file storage permission", "grant"]),
  "fs:revokeGrants": ops(["POST", "revoke file storage permission grants", "revoke"]),
  "fs:containers": ops(["GET", "list file storage containers", "read"], ["POST", "create file storage container", "create"]),
  "fs:getByUser": ops(["GET", "read file storage containers by user", "read"]),
  "fs:activate": ops(["POST", "activate file storage container", "update"]),
  "fs:archive": ops(["POST", "archive file storage container", "update"]),
  "fs:unarchive": ops(["POST", "unarchive file storage container", "update"]),
  "fs:lock": ops(["POST", "lock file storage container", "lock"]),
  "fs:unlock": ops(["POST", "unlock file storage container", "unlock"]),
  "fs:permanentDelete": ops(["POST", "permanently delete file storage container", "permanent delete"]),
  "fs:provisionMigrationContainers": ops(["POST", "provision file storage migration containers", "create"]),
  "fs:restore": ops(["POST", "restore file storage container", "restore"]),
  "fs:transferPrincipalOwnership": ops(["POST", "transfer file storage principal ownership", "transfer"]),
  "fs:drive": ops(["GET", "read file storage container drive", "read"]),
  "fs:columns": ops(["GET", "list file storage container columns", "read"], ["POST", "create file storage container column", "create"], ["PATCH", "update file storage container columns", "update"]),
  "fs:sourceColumn": ops(["GET", "read file storage container source column", "read"]),
  "fs:customProperties": ops(["GET", "read file storage custom properties", "read"], ["PATCH", "update file storage custom properties", "update"]),
  "fs:migrationJobs": ops(["GET", "list file storage migration jobs", "read"], ["POST", "create file storage migration job", "create"]),
  "fs:progressEvents": ops(["GET", "list file storage migration progress events", "read"], ["POST", "create file storage migration progress event", "create"]),
  "fs:recycleBin": ops(["GET", "read file storage recycle bin", "read"], ["PATCH", "update file storage recycle bin", "update"], ["DELETE", "delete file storage recycle bin", "delete"]),
  "fs:recycleBinItems": ops(["GET", "list file storage recycle bin items", "read"], ["POST", "create file storage recycle bin item", "create"]),
  "fs:recycleBinItem": crud("file storage recycle bin item"),
  "fs:container": crud("file storage container"),
  "fs:column": crud("file storage container column"),
  "fs:migrationJob": crud("file storage migration job"),
  "fs:progressEvent": crud("file storage migration progress event"),
  "fs:permission": crud("file storage permission"),
  "fs:sharePointGroup": crud("SharePoint group of a file storage container"),
  "fs:member": crud("file storage SharePoint group member"),
  "fs:containerTypeRegistration": { ...crud("file storage container type registration"), PUT: { task: "replace file storage container type registration", effect: "update" } },
  "fs:appPermissionGrant": { ...crud("file storage application permission grant"), PUT: { task: "replace file storage application permission grant", effect: "update" } },
  "fs:containerType": crud("file storage container type"),
  "fs:deletedContainer": crud("deleted file storage container"),
  "fs:recycleBinRestore": ops(["POST", "restore file storage recycle bin items", "restore"]),
  "fs:recycleBinDelete": ops(["POST", "permanently delete file storage recycle bin items", "permanent delete"]),
  "fs:recycleBinSettings": ops(["PATCH", "update file storage recycle bin settings", "update"]),
  "fs:createdByUser": ops(["GET", "read creating user identity", "read"]),
  "fs:lastModifiedByUser": ops(["GET", "read last modifying user identity", "read"]),
  "fs:mailboxSettings": ops(["GET", "read user mailbox settings", "read"], ["PATCH", "update user mailbox settings", "update"]),
  "fs:serviceProvisioningErrors": ops(["GET", "read provisioning errors", "read"]),
  "fs:customProperty": ops(["GET", "read file storage custom property", "read"]),
  "fs:count": ops(["GET", "count file storage collection members", "read"]),
  "fs:sharePointGroups": ops(["GET", "list SharePoint groups of a file storage container", "read"], ["POST", "create SharePoint group of a file storage container", "membership"]),
  "fs:members": ops(["GET", "list members of a file storage SharePoint group", "read"], ["POST", "add member to a file storage SharePoint group", "membership"]),
  "fs:deletedContainers": ops(["GET", "list deleted file storage containers", "read"], ["POST", "create deleted file storage container", "create"]),
};

const FS_REF: Readonly<Record<string, string>> = {
  containers: "fs:container", columns: "fs:column", migrationJobs: "fs:migrationJob", progressEvents: "fs:progressEvent",
  permissions: "fs:permission", sharePointGroups: "fs:sharePointGroup", members: "fs:member",
  containerTypeRegistrations: "fs:containerTypeRegistration", applicationPermissionGrants: "fs:appPermissionGrant",
  containerTypes: "fs:containerType", deletedContainers: "fs:deletedContainer", customProperties: "fs:customProperty",
};

function storageGroup(owner: Owner, method: Method, segs: readonly string[], named: readonly string[]): Parsed | undefined {
  const last = segs.at(-1);
  if (last === undefined) return { owner, group: "fs:root", surface: "", method };
  if (PLACEHOLDER.test(last)) {
    const parentFs = named.at(-1);
    const ref = parentFs === "items" && named.at(-2) === "recycleBin" ? "fs:recycleBinItem" : parentFs === undefined ? undefined : FS_REF[parentFs];
    return ref === undefined ? undefined : { owner, group: ref, surface: "", method };
  }
  if (last === "$count") return { owner, group: "fs:count", surface: "", method };
  if (last === "items" && named.at(-2) === "recycleBin") return { owner, group: "fs:recycleBinItems", surface: "", method };
  if (last === "restore" && named.includes("recycleBin")) return { owner, group: "fs:recycleBinRestore", surface: "", method };
  if (last === "delete" && named.includes("recycleBin")) return { owner, group: "fs:recycleBinDelete", surface: "", method };
  if (last === "settings" && named.includes("recycleBin")) return { owner, group: "fs:recycleBinSettings", surface: "", method };
  const group = "fs:" + last;
  return group in STORAGE ? { owner, group, surface: "", method } : undefined;
}

function parse(row: Source): Parsed | undefined {
  const method = METHODS.find(m => m === row.method);
  if (method === undefined) return undefined;
  const path = (row.path ?? "").replace(/\([^)]*\)/g, "");
  const cut = path.replace(/\(.*$/, "");
  const owner = OWNERS.find(o => o.match.test(cut));
  if (owner === undefined) return undefined;
  const rest = cut.replace(owner.match, "");
  const segs = rest.split("/").filter(Boolean).map(s => s.replace(/:$/, ""));
  const named = segs.filter(s => !PLACEHOLDER.test(s));
  if (owner.storage) return storageGroup(owner, method, segs, named);
  const surface = named.includes("list") && named.at(-1) !== "list" ? " in SharePoint list" : "";
  const last = segs.at(-1);
  if (last === undefined) return { owner, group: owner.collection ? "driveCollection" : "drive", surface, method };
  if (PLACEHOLDER.test(last)) {
    const parent = named.at(-1);
    const group = parent === undefined ? "drive" : REF[parent];
    return group === undefined ? undefined : { owner, group, surface, method, member: parent === undefined && owner.collection === true };
  }
  const parent = named.at(-2);
  if (last === "content") return { owner, group: parent === "versions" ? "versionContent" : "content", surface, method };
  const group = ALIAS[last] ?? last;
  return group in GROUPS ? { owner, group, surface, method } : undefined;
}

function family(p: Parsed): Family | undefined {
  const entry = (p.owner.storage ? STORAGE : GROUPS)[p.group];
  const action = entry?.[p.method];
  if (action === undefined) return undefined;
  const base = { task: action.task + p.surface, target: p.member === true ? "drive by id in " + p.owner.target : p.owner.target, effect: action.effect };
  return p.owner.review === undefined ? base : { ...base, status: "review", reason: p.owner.review };
}

const groupIds = [...Object.keys(GROUPS), ...Object.keys(STORAGE)];

export const area: Area = {
  topic: "Files",
  rules: groupIds.map(id => ({
    id,
    classify: (row: Source) => {
      const p = parse(row);
      return p !== undefined && p.group === id ? family(p) : undefined;
    },
  })),
};

import type { Resolution } from "../resolution.ts";

// Resolved: list drives, drive root children, drive item, item children, versions, text range with Office siblings, and text download are proven against pinned source rows. Root children is an omission and a beta alternate.
const fileResolutions: readonly Resolution[] = Object.freeze([
  {"sourceId":"v1.0:me.ListDrives","kind":"selected","transportId":"files.drives.list","reason":"Pinned v1.0 drive-list documents GET /me/drives with Files.Read; the registered ownDrive producer matches method, path, scope, projection, paging, and preconditions.","version":"v1.0","method":"GET","path":"/me/drives","scope":"Files.Read","documentation":"drive-list","target":"me","effect":"read","authority":"files.drives.list","projection":"{\"id\":\"driveId\",\"name\":\"string\",\"driveType\":\"string\"}","paging":"page","preconditions":"{\"produces\":{\"field\":\"id\",\"kind\":\"files.drive\"},\"ownDrive\":true}"},
  {siblings: [...libraryChildren, ...navigationProofs("browse")], "sourceId":"v1.0:resources/onedrive.md#GET /drives/{}/root/children","kind":"omission","transportId":"files.drive.root.children.list","reason":"Pinned v1.0 resources/onedrive.md documents GET /drives/{drive-id}/root/children with driveitem-list-children and Files.Read; the registered transport binds the drive segment to the producer-bound driveId.","version":"v1.0","method":"GET","path":"/drives/{}/root/children","scope":"Files.Read","documentation":"driveitem-list-children","target":"drives","effect":"read","authority":"files.drive.root.children.list","projection":"{\"id\":\"driveItemId\",\"name\":\"string\",\"size\":\"number\"}","paging":"page","preconditions":"{\"args\":{\"driveId\":\"driveId\"},\"ids\":{\"drive-id\":\"driveId\"},\"produces\":{\"field\":\"id\",\"kind\":\"files.driveItem\"},\"consumes\":{\"driveId\":{\"kind\":\"files.drive\",\"from\":[\"files.drives.list\"]}},\"fileEvidence\":true,\"workbookEvidence\":true,\"localItem\":true,\"matchArgs\":{\"parentReference.driveId\":\"driveId\"}}"},
  {"sourceId":"beta:resources/onedrive.md#GET /drives/{}/root/children","kind":"alternate","transportId":"files.drive.root.children.list","reason":"Pinned beta resources/onedrive.md documents the same GET /drives/{drive-id}/root/children route with the same driveitem-list-children page and Files.Read scope, so the registered v1.0 transport is the equivalent proof.","version":"beta","method":"GET","path":"/drives/{}/root/children","scope":"Files.Read","documentation":"driveitem-list-children","target":"drives","effect":"read","authority":"files.drive.root.children.list","projection":"{\"id\":\"driveItemId\",\"name\":\"string\",\"size\":\"number\"}","paging":"page","preconditions":"{\"args\":{\"driveId\":\"driveId\"},\"ids\":{\"drive-id\":\"driveId\"},\"produces\":{\"field\":\"id\",\"kind\":\"files.driveItem\"},\"consumes\":{\"driveId\":{\"kind\":\"files.drive\",\"from\":[\"files.drives.list\"]}},\"fileEvidence\":true,\"workbookEvidence\":true,\"localItem\":true,\"matchArgs\":{\"parentReference.driveId\":\"driveId\"}}"},
  {siblings: [...navigationProofs("get"), sharingStatus],"sourceId":"v1.0:drives.GetItems","kind":"selected","transportId":"files.drive.item.get","reason":"Pinned v1.0 driveitem-get documents GET /drives/{drive-id}/items/{driveItem-id} with Files.Read, and the registered single read binds drive and item to producer-bound references.","version":"v1.0","method":"GET","path":"/drives/{drive-id}/items/{driveItem-id}","scope":"Files.Read","documentation":"driveitem-get","target":"drives","effect":"read","authority":"files.drive.item.get","projection":"{\"id\":\"driveItemId\",\"name\":\"string\",\"size\":\"number\"}","paging":"single","preconditions":"{\"args\":{\"driveId\":\"driveId\",\"driveItemId\":\"driveItemId\"},\"ids\":{\"drive-id\":\"driveId\",\"driveItem-id\":\"driveItemId\"},\"consumes\":{\"driveId\":{\"kind\":\"files.drive\",\"from\":[\"files.drives.list\"]},\"driveItemId\":{\"kind\":\"files.driveItem\",\"from\":[\"files.drive.root.children.list\",\"files.drive.item.children.list\",\"files.drive.root.byName.get\"],\"parents\":[\"driveId\"]}},\"localItem\":true,\"matchArgs\":{\"parentReference.driveId\":\"driveId\"}}"},
  {siblings: navigationProofs("children"),"sourceId":"v1.0:drives.items.ListChildren","kind":"selected","transportId":"files.drive.item.children.list","reason":"Pinned v1.0 driveitem-list-children documents GET /drives/{drive-id}/items/{driveItem-id}/children with Files.Read, and the registered page read binds the parent drive and parent item to producer-bound references.","version":"v1.0","method":"GET","path":"/drives/{drive-id}/items/{driveItem-id}/children","scope":"Files.Read","documentation":"driveitem-list-children","target":"drives","effect":"read","authority":"files.drive.item.children.list","projection":"{\"id\":\"driveItemId\",\"name\":\"string\",\"size\":\"number\"}","paging":"page","preconditions":"{\"args\":{\"driveId\":\"driveId\",\"driveItemId\":\"driveItemId\"},\"ids\":{\"drive-id\":\"driveId\",\"driveItem-id\":\"driveItemId\"},\"produces\":{\"field\":\"id\",\"kind\":\"files.driveItem\"},\"consumes\":{\"driveId\":{\"kind\":\"files.drive\",\"from\":[\"files.drives.list\"]},\"driveItemId\":{\"kind\":\"files.driveItem\",\"from\":[\"files.drive.root.children.list\",\"files.drive.item.children.list\"],\"parents\":[\"driveId\"]}},\"fileEvidence\":true,\"workbookEvidence\":true,\"localItem\":true,\"matchArgs\":{\"parentReference.driveId\":\"driveId\",\"parentReference.id\":\"driveItemId\"}}"},
  {"sourceId":"v1.0:drives.items.ListVersions","kind":"selected","transportId":"files.drive.item.versions.list","reason":"Pinned v1.0 driveitem-list-versions documents GET /drives/{drive-id}/items/{driveItem-id}/versions with Files.Read, and the registered page read binds the drive and item to producer-bound references.","version":"v1.0","method":"GET","path":"/drives/{drive-id}/items/{driveItem-id}/versions","scope":"Files.Read","documentation":"driveitem-list-versions","target":"drives","effect":"read","authority":"files.drive.item.versions.list","projection":"{\"id\":\"versionId\",\"size\":\"number\"}","paging":"page","preconditions":"{\"args\":{\"driveId\":\"driveId\",\"driveItemId\":\"driveItemId\"},\"ids\":{\"drive-id\":\"driveId\",\"driveItem-id\":\"driveItemId\"},\"produces\":{\"field\":\"id\",\"kind\":\"files.version\"},\"consumes\":{\"driveId\":{\"kind\":\"files.drive\",\"from\":[\"files.drives.list\"]},\"driveItemId\":{\"kind\":\"files.driveItem\",\"from\":[\"files.drive.root.children.list\",\"files.drive.item.children.list\"],\"parents\":[\"driveId\"]}}}"},
  {"sourceId":"beta:drives.GetItemsContentStream","kind":"selected","transportId":"files.textRange","reason":"Pinned beta driveitem-get-contentstream documents GET /drives/{drive-id}/items/{driveItem-id}/contentStream with Files.Read; the registered textRange read binds drive and item to producer-bound references and sends the Range as a header.","version":"beta","method":"GET","path":"/drives/{drive-id}/items/{driveItem-id}/contentStream","scope":"Files.Read","documentation":"driveitem-get-contentstream","target":"drives","effect":"read","authority":"files.textRange","projection":"{\"base64\":\"string\",\"mediaType\":\"string\",\"offset\":\"number\",\"total\":\"number\"}","paging":"single","preconditions":"{\"args\":{\"driveId\":\"driveId\",\"driveItemId\":\"driveItemId\",\"offset\":\"integer\",\"length\":\"integer\"},\"ids\":{\"drive-id\":\"driveId\",\"driveItem-id\":\"driveItemId\"},\"consumes\":{\"driveId\":{\"kind\":\"files.drive\",\"from\":[\"files.drives.list\"]},\"driveItemId\":{\"kind\":\"files.driveItem\",\"from\":[\"files.drive.root.children.list\",\"files.drive.item.children.list\",\"files.drive.root.byName.get\"],\"parents\":[\"driveId\"]}},\"binary\":\"textRange\",\"binaryHelpers\":[{\"operationId\":\"drives.GetItems\",\"version\":\"v1.0\",\"method\":\"GET\",\"path\":\"/drives/{drive-id}/items/{driveItem-id}\",\"documentation\":\"driveitem-get\",\"scope\":\"Files.Read\",\"consumer\":\"drives.GetItemsContentStream\",\"authority\":\"files.textRange\",\"body\":null}]}","siblings":[{"sourceId":"beta:drives.GetItemsContentStream","kind":"selected","transportId":"files.document.docx","reason":"Sibling proof for read-only docx text on the pinned beta contentStream row with Files.Read; the registered docx read binds drive and item to producer-bound references and enforces the docx MIME kind.","version":"beta","method":"GET","path":"/drives/{drive-id}/items/{driveItem-id}/contentStream","scope":"Files.Read","documentation":"driveitem-get-contentstream","target":"drives","effect":"read","authority":"files.document.docx","projection":"{\"format\":\"string\",\"source\":\"string\",\"text\":\"string\",\"truncated\":\"boolean\"}","paging":"single","preconditions":"{\"args\":{\"driveId\":\"driveId\",\"driveItemId\":\"driveItemId\"},\"ids\":{\"drive-id\":\"driveId\",\"driveItem-id\":\"driveItemId\"},\"consumes\":{\"driveId\":{\"kind\":\"files.drive\",\"from\":[\"files.drives.list\"]},\"driveItemId\":{\"kind\":\"files.driveItem\",\"from\":[\"files.drive.root.children.list\",\"files.drive.item.children.list\",\"files.drive.root.byName.get\"],\"parents\":[\"driveId\"]}},\"binary\":\"docx\",\"binaryHelpers\":[{\"operationId\":\"drives.GetItems\",\"version\":\"v1.0\",\"method\":\"GET\",\"path\":\"/drives/{drive-id}/items/{driveItem-id}\",\"documentation\":\"driveitem-get\",\"scope\":\"Files.Read\",\"consumer\":\"drives.GetItemsContentStream\",\"authority\":\"files.document.docx\",\"body\":null}]}"},{"sourceId":"beta:drives.GetItemsContentStream","kind":"selected","transportId":"files.document.pptx","reason":"Sibling proof for read-only pptx text on the pinned beta contentStream row with Files.Read; the registered pptx read binds drive and item to producer-bound references and enforces the pptx MIME kind.","version":"beta","method":"GET","path":"/drives/{drive-id}/items/{driveItem-id}/contentStream","scope":"Files.Read","documentation":"driveitem-get-contentstream","target":"drives","effect":"read","authority":"files.document.pptx","projection":"{\"format\":\"string\",\"source\":\"string\",\"text\":\"string\",\"truncated\":\"boolean\"}","paging":"single","preconditions":"{\"args\":{\"driveId\":\"driveId\",\"driveItemId\":\"driveItemId\"},\"ids\":{\"drive-id\":\"driveId\",\"driveItem-id\":\"driveItemId\"},\"consumes\":{\"driveId\":{\"kind\":\"files.drive\",\"from\":[\"files.drives.list\"]},\"driveItemId\":{\"kind\":\"files.driveItem\",\"from\":[\"files.drive.root.children.list\",\"files.drive.item.children.list\",\"files.drive.root.byName.get\"],\"parents\":[\"driveId\"]}},\"binary\":\"pptx\",\"binaryHelpers\":[{\"operationId\":\"drives.GetItems\",\"version\":\"v1.0\",\"method\":\"GET\",\"path\":\"/drives/{drive-id}/items/{driveItem-id}\",\"documentation\":\"driveitem-get\",\"scope\":\"Files.Read\",\"consumer\":\"drives.GetItemsContentStream\",\"authority\":\"files.document.pptx\",\"body\":null}]}"},{"sourceId":"beta:drives.GetItemsContentStream","kind":"selected","transportId":"files.document.xlsx","reason":"Sibling proof for read-only xlsx text on the pinned beta contentStream row with Files.Read; the registered xlsx read binds drive and item to producer-bound references and enforces the xlsx MIME kind.","version":"beta","method":"GET","path":"/drives/{drive-id}/items/{driveItem-id}/contentStream","scope":"Files.Read","documentation":"driveitem-get-contentstream","target":"drives","effect":"read","authority":"files.document.xlsx","projection":"{\"format\":\"string\",\"source\":\"string\",\"text\":\"string\",\"truncated\":\"boolean\"}","paging":"single","preconditions":"{\"args\":{\"driveId\":\"driveId\",\"driveItemId\":\"driveItemId\"},\"ids\":{\"drive-id\":\"driveId\",\"driveItem-id\":\"driveItemId\"},\"consumes\":{\"driveId\":{\"kind\":\"files.drive\",\"from\":[\"files.drives.list\"]},\"driveItemId\":{\"kind\":\"files.driveItem\",\"from\":[\"files.drive.root.children.list\",\"files.drive.item.children.list\",\"files.drive.root.byName.get\"],\"parents\":[\"driveId\"]}},\"binary\":\"xlsx\",\"binaryHelpers\":[{\"operationId\":\"drives.GetItems\",\"version\":\"v1.0\",\"method\":\"GET\",\"path\":\"/drives/{drive-id}/items/{driveItem-id}\",\"documentation\":\"driveitem-get\",\"scope\":\"Files.Read\",\"consumer\":\"drives.GetItemsContentStream\",\"authority\":\"files.document.xlsx\",\"body\":null}]}"}]},
  {"sourceId":"beta:drives.items.ListVersions","kind":"alternate","transportId":"files.drive.item.versions.list","reason":"Pinned beta driveitem-list-versions documents the same GET /drives/{drive-id}/items/{driveItem-id}/versions route with Files.Read, the same version id and size fields, and the same OpenAPI pageable nextLink marker and parameter names as v1.0; paging is proved only by the list response shape, not a documented beta runtime.","version":"beta","method":"GET","path":"/drives/{drive-id}/items/{driveItem-id}/versions","scope":"Files.Read","documentation":"driveitem-list-versions","target":"drives","effect":"read","authority":"files.drive.item.versions.list","projection":"{\"id\":\"versionId\",\"size\":\"number\"}","paging":"page","preconditions":"{\"args\":{\"driveId\":\"driveId\",\"driveItemId\":\"driveItemId\"},\"ids\":{\"drive-id\":\"driveId\",\"driveItem-id\":\"driveItemId\"},\"produces\":{\"field\":\"id\",\"kind\":\"files.version\"},\"consumes\":{\"driveId\":{\"kind\":\"files.drive\",\"from\":[\"files.drives.list\"]},\"driveItemId\":{\"kind\":\"files.driveItem\",\"from\":[\"files.drive.root.children.list\",\"files.drive.item.children.list\"],\"parents\":[\"driveId\"]}}}"},
  {"sourceId":"v1.0:drives.GetItemsContent","kind":"selected","transportId":"files.textDownload","reason":"Build-only evidence: pinned v1.0 driveitem-get-content documents GET /drives/{drive-id}/items/{driveItem-id}/content with Files.Read. The redirect target is unverified and not released.","version":"v1.0","method":"GET","path":"/drives/{drive-id}/items/{driveItem-id}/content","scope":"Files.Read","documentation":"driveitem-get-content","target":"drives","effect":"read","authority":"files.textDownload","projection":"{\"base64\":\"string\",\"mediaType\":\"string\",\"offset\":\"number\",\"total\":\"number\"}","paging":"single","preconditions":"{\"args\":{\"driveId\":\"driveId\",\"driveItemId\":\"driveItemId\",\"offset\":\"integer\",\"length\":\"integer\"},\"ids\":{\"drive-id\":\"driveId\",\"driveItem-id\":\"driveItemId\"},\"consumes\":{\"driveId\":{\"kind\":\"files.drive\",\"from\":[\"files.drives.list\"]},\"driveItemId\":{\"kind\":\"files.driveItem\",\"from\":[\"files.drive.root.children.list\",\"files.drive.item.children.list\"],\"parents\":[\"driveId\"]}},\"binary\":\"textDownload\",\"binaryHelpers\":[{\"operationId\":\"drives.GetItems\",\"version\":\"v1.0\",\"method\":\"GET\",\"path\":\"/drives/{drive-id}/items/{driveItem-id}\",\"documentation\":\"driveitem-get\",\"scope\":\"Files.Read\",\"consumer\":\"drives.GetItemsContent\",\"authority\":\"files.textDownload\",\"body\":null}]}"},
  {"sourceId":"v1.0:api/driveitem-search.md#GET /drives/{}/root/search(q='{}')","kind":"omission","transportId":"files.drive.root.search","reason":"Pinned v1.0 driveitem-search documents GET /drives/{drive-id}/root/search(q=...) with Files.Read; the registered bounded q read binds the drive to the producer and checks parent and remote identity.","version":"v1.0","method":"GET","path":"/drives/{}/root/search(q='{}')","scope":"Files.Read","documentation":"driveitem-search","target":"drives","effect":"read","authority":"files.drive.root.search","projection":"{\"name\":\"string\",\"size\":\"number\",\"file\":{\"nullable\":{\"mimeType\":\"string\"}},\"folder\":{\"nullable\":{\"childCount\":\"number\"}}}","paging":"page","preconditions":"{\"args\":{\"driveId\":\"driveId\",\"q\":\"text\"},\"ids\":{\"drive-id\":\"driveId\"},\"consumes\":{\"driveId\":{\"kind\":\"files.drive\",\"from\":[\"files.drives.list\"]}},\"driveSearch\":true,\"localItem\":true,\"pagingKey\":\"$skipToken\",\"matchArgs\":{\"parentReference.driveId\":\"driveId\"}}"},
  {"sourceId":"v1.0:api/driveitem-get.md#GET /me/drive/root","kind":"omission","transportId":"files.drive.root.get","reason":"Pinned v1.0 driveitem-get documents GET /me/drive/root in its request example with Files.Read on the page. The bounded root read is bound to the business drive and checks root identity before issuing a root reference.","version":"v1.0","method":"GET","path":"/me/drive/root","scope":"Files.Read","documentation":"driveitem-get","target":"me","effect":"read","authority":"files.drive.root.get","projection":"{\"id\":\"driveItemId\"}","paging":"single","preconditions":"{\"args\":{\"driveId\":\"driveId\"},\"produces\":{\"field\":\"id\",\"kind\":\"files.driveRoot\"},\"consumes\":{\"driveId\":{\"kind\":\"files.drive\",\"from\":[\"files.drives.list\"]}},\"rootEvidence\":true,\"localItem\":true,\"matchArgs\":{\"parentReference.driveId\":\"driveId\"}}"},
  {"sourceId":"v1.0:api/driveitem-get.md#GET /drives/{}/root:/{}","kind":"omission","transportId":"files.drive.root.byName.get","reason":"The documented v1.0 driveitem-get item-path route is restricted to one exact name in the selected owned business root. Require matching root, drive, parent, realm and file evidence before issuing a reference.","version":"v1.0","method":"GET","path":"/drives/{}/root:/{}","scope":"Files.Read","documentation":"driveitem-get","target":"drives","effect":"read","authority":"files.drive.root.byName.get","projection":"{\"id\":\"driveItemId\",\"name\":\"string\",\"size\":\"number\"}","paging":"single","preconditions":"{\"args\":{\"driveId\":\"driveId\",\"driveItemId\":\"driveItemId\",\"name\":\"text\"},\"ids\":{\"drive-id\":\"driveId\"},\"produces\":{\"field\":\"id\",\"kind\":\"files.driveItem\"},\"consumes\":{\"driveId\":{\"kind\":\"files.drive\",\"from\":[\"files.drives.list\"]},\"driveItemId\":{\"kind\":\"files.driveRoot\",\"from\":[\"files.drive.root.get\"],\"parents\":[\"driveId\"]}},\"fileEvidence\":true,\"localItem\":true,\"matchArgs\":{\"parentReference.driveId\":\"driveId\",\"parentReference.id\":\"driveItemId\"}}"},
]);

const itemAlternates: Resolution[] = fileResolutions.flatMap(proof => {
  if (proof.kind !== "selected" || !["v1.0:drives.GetItems", "v1.0:drives.items.ListChildren"].includes(proof.sourceId)) return [];
  const { siblings: _siblings, ...primary } = proof;
  return [{ ...primary, sourceId: proof.sourceId.replace(/^v1[.]0:/, "beta:"), kind: "alternate" as const, version: "beta" as const,
    reason: "Both versions document the same drive and item selector, Files.Read and metadata fields. Keep v1.0 paging and the separate location proofs." }];
});
export const resolutions: readonly Resolution[] = Object.freeze([...fileResolutions, ...itemAlternates, sharingRoles, sharingAlternate, ...ownerProofs, ...metricProofs, ...defaultProofs, ...selectorProofs, ...ownerAlternates(fileResolutions), ...homeResolutions, ...locationResolutions]);
