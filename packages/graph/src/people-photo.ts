import { z } from "zod";
import type { ReadSpec } from "./contracts.ts";
import { GraphError, object } from "./mail.ts";

// The profilePhoto-id placeholder in these three GETs is a requested rendition,
// not an object identifier. Entra may have other sizes. Do not guess them.
export const photoSize = z.enum(["48x48", "64x64", "96x96", "120x120", "240x240", "360x360", "432x432", "504x504", "648x648"]);
const dimensions = { width: "number", height: "number" } as const;
const base = {
  method: "GET", effect: "read", revision: "1", version: "v1.0", scope: "ProfilePhoto.Read.All",
  documentation: "profilephoto-get", paging: "single", fields: dimensions,
} as const;
const size = { size: "photoSize" } as const;
const image = { binary: "photo", fields: { base64: "string", mediaType: "string" } } as const;
const user = {
  ...base, target: "users", topic: "people.colleague", sharedResource: "people",
  args: { userId: "guid" }, ids: { "user-id": "userId" },
  consumes: { userId: { kind: "people.member", from: ["people.directory.member"] } },
} as const;
const group = {
  ...base, target: "groups", topic: "people.groups", groupMail: true,
  args: { groupId: "guid" }, ids: { "group-id": "groupId" },
  consumes: { groupId: { kind: "mail.group", from: ["mail.groups.memberships"] } },
} as const;
const groupSizes = { ...group, paging: "page", documentation: "group-list-photos" } as const;
const specs = [
  { ...base, op: "people.profile.sizedPhoto", target: "me", scope: "User.Read", topic: "people.profile",
    operationId: "me.GetPhotos", path: "/me/photos/{profilePhoto-id}", args: size },
  { ...user, op: "people.colleague.sizedPhoto", operationId: "users.GetPhotos",
    path: "/users/{user-id}/photos/{profilePhoto-id}", args: { ...user.args, ...size } },
  { ...user, ...image, op: "people.colleague.image", operationId: "users.GetPhotoContent", path: "/users/{user-id}/photo/$value" },
  { ...group, op: "people.groups.photo", operationId: "groups.GetPhoto", path: "/groups/{group-id}/photo" },
  { ...group, ...image, op: "people.groups.image", operationId: "groups.GetPhotoContent", path: "/groups/{group-id}/photo/$value" },
  { ...group, op: "people.groups.sizedPhoto", operationId: "groups.GetPhotos",
    path: "/groups/{group-id}/photos/{profilePhoto-id}", args: { ...group.args, ...size } },
  { ...groupSizes, op: "people.groups.sizes", operationId: "groups.ListPhotos", path: "/groups/{group-id}/photos" },
  { ...groupSizes, op: "people.groups.joinedSizes", ownPeople: true, target: "users",
    operationId: "v1.0:api/group-list-photos.md#GET /users/{}/joinedGroups/{}/photos",
    path: "/users/{user-id}/joinedGroups/{group-id}/photos" },
] as const;

export function photoSpecs() { return structuredClone(specs); }

export function photoPolicy(spec: ReadSpec) {
  const expected = specs.find(item => item.op === spec.op);
  if (!expected && !spec.op.startsWith("people.groups.") && !spec.path.includes("{profilePhoto-id}") &&
      !Object.values(spec.args ?? {}).includes("photoSize") &&
      !/^\/(?:groups\/[^/]+|users\/[^/]+(?:\/joinedGroups\/[^/]+)?)\/(?:photos(?:\/|$)|photo\/\$value$)/i.test(spec.path)) return;
  const { label: _label, example: _example, terms: _terms, description: _description, source: _source, ...wire } = spec;
  if (!expected || Object.keys(wire).length !== Object.keys(expected).length ||
      !Object.entries(expected).every(([key, value]) => JSON.stringify(Reflect.get(wire, key)) === JSON.stringify(value))) {
    throw new Error("Invalid profile photo contract");
  }
  return expected;
}

export function checkPhoto(row: unknown, size: unknown, folderId?: unknown) {
  const bound = size === undefined ? 0x7fffffff : Number(photoSize.parse(size).split("x")[0]);
  const dimension = (n: unknown) => typeof n === "number" && Number.isInteger(n) && n > 0 && n <= bound;
  // A profilePhoto has its own ID and no required parent field. Folder reads
  // use the contact's move-sensitive ID, sealed under the selected folder.
  if (!object(row) || !dimension(row.width) || !dimension(row.height) ||
      (folderId !== undefined && Object.hasOwn(row, "parentFolderId") && row.parentFolderId !== folderId) ||
      (row["@odata.type"] !== undefined && row["@odata.type"] !== "#microsoft.graph.profilePhoto")) {
    throw new GraphError("provider_error");
  }
}
