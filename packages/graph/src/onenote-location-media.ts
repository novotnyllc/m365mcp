import { createHash } from "node:crypto";
import type { ReadSpec } from "./contracts.ts";
import { GraphError, id, object } from "./mail.ts";
import type { MediaCall } from "./media.ts";
import { noteLocation, verifyNoteLocation } from "./onenote-locations.ts";
import { readLinkedResource } from "./onenote-resource.ts";
import { identifiers } from "./projection.ts";
import type { resolveReferences } from "./references.ts";

export type LocationMedia = "noteLocationText" | "noteLocationResource";
const select = "id,title,lastModifiedDateTime";
const expand = "parentNotebook(select=id,displayName,userRole,isShared),parentSection(select=id,displayName)";
const parents = ["parentNotebook", "parentSection"];

export function locationMediaHelpers(spec: ReadSpec, bound: Set<string>) {
  if (!noteLocation(spec)?.boundary || spec.method !== "GET" ||
      spec.binary !== "noteLocationText" && spec.binary !== "noteLocationResource") throw new Error("Invalid notebook location");
  const prefix = spec.target === "groups" ? "/groups/{group-id}" : "/sites/{site-id}";
  const path = prefix + "/onenote/pages/{onenotePage-id}";
  const common = { version: "v1.0", method: "GET", scope: spec.scope, authority: spec.op,
    consumer: spec.operationId, documentation: "page-get", body: null };
  const page = { ...common, operationId: spec.target + ".onenote.GetPages", path, select, expand };
  if (spec.binary === "noteLocationText") return [page];
  for (const key of ["pageId", "image", "index"]) bound.add(key);
  return [page, { ...common, operationId: spec.target + ".onenote.GetPagesContent", path: path + "/content" }];
}

function invalid(): never { throw new GraphError("provider_error"); }

// The sealed reference already carries the exact account, parent location,
// issuer limits and expiry. Also bind the observed page, version and audience.
export function locationPageStamp(row: unknown) {
  verifyNoteLocation(row, { expand: parents, recent: false, detail: false });
  if (!object(row) || typeof row.id !== "string" || !id.test(row.id) ||
      ["@odata.nextLink", "@odata.deltaLink", "@removed", "value", "error"].some(key => Object.hasOwn(row, key)) ||
      !object(row.parentNotebook) || !object(row.parentSection)) invalid();
  const book = row.parentNotebook;
  const section = row.parentSection;
  if (section.parentNotebook !== undefined &&
      (!object(section.parentNotebook) || section.parentNotebook.id !== book.id)) invalid();
  return createHash("sha256").update(JSON.stringify([row.id, row.title, row.lastModifiedDateTime,
    book.id, book.displayName, book.userRole, book.isShared, section.id, section.displayName])).digest("base64url");
}

type Row = Record<string, unknown>;
export async function readLocationMedia(binary: LocationMedia, url: URL, values: unknown,
  proof: Awaited<ReturnType<typeof resolveReferences>> | undefined, metadata: (url: string) => Promise<Row>,
  send: (call: MediaCall) => Promise<Row>, textRequest: MediaCall) {
  if (!object(values) || !proof) invalid();
  const { siteId, groupId, pageId, index, image } = values;
  const site = siteId !== undefined;
  const location = site ? siteId : groupId;
  if (typeof location !== "string" || site && groupId !== undefined ||
      !(site ? identifiers.siteId : identifiers.guid).safeParse(location).success ||
      typeof pageId !== "string" || !id.test(pageId)) invalid();
  const target = site ? "sites" : "groups";
  const root = "https://graph.microsoft.com/v1.0/" + target + "/" + encodeURIComponent(location) + "/onenote/";
  const page = root + "pages/" + encodeURIComponent(pageId);
  const stamp = proof.notePages.get("pageId");
  if (!stamp || url.href !== page + "/content" || textRequest.url !== url.href ||
      !proof.ancestors.some(a => a.id === "onenote." + target + ".pages") ||
      !proof.ancestors.some(a => a.id === (site ? "sharepoint.sites.get" : "mail.groups.memberships"))) invalid();
  const lookup = new URL(page);
  lookup.searchParams.set("$select", select);
  lookup.searchParams.set("$expand", expand);
  async function verify() {
    const row = await metadata(lookup.href);
    if (row.id !== pageId || locationPageStamp(row) !== stamp) throw new GraphError("unavailable");
  }
  await verify();
  let result: Row;
  if (binary === "noteLocationText") result = await send(textRequest);
  else {
    if (typeof index !== "number" || !Number.isInteger(index) || index < 1 || index > 10 || typeof image !== "boolean") invalid();
    result = await readLinkedResource(root, pageId, index, image, send);
  }
  await verify();
  if (typeof result.text !== "string" ||
      /[[\]\\\x60*\p{Default_Ignorable_Code_Point}]|~~|_.*_|^\s*(?:#+|[-+]|\d+[.)])\s|[\p{L}\d-]+\.\p{L}{2,}\b/imu.test(result.text)) invalid();
  return result;
}
