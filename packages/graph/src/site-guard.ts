import { z } from "zod";
import { GraphError, object } from "./mail.ts";
import { identifiers } from "./projection.ts";
import type { ReadSpec } from "./contracts.ts";

export const siteQuery = z.string().min(2).max(80)
  .regex(/^[\p{L}\p{N}][\p{L}\p{N}\p{M}]*(?: [\p{L}\p{N}][\p{L}\p{N}\p{M}]*)*$/u)
  .refine(query => query === query.normalize("NFKC") && !/(?:^| )(?:AND|OR|NOT|NEAR|ONEAR|XRANK)(?: |$)/i.test(query));

const itemPath = "/sites/{site-id}/lists/{list-id}/items/{listItem-id}";
const search = "sharepoint.sites.search";
const getSite = "sharepoint.sites.get";
const text = { optional: { nullable: "string" } };
const siteId = { kind: "sharepoint.site", from: ["sharepoint.sites.followed", "sharepoint.sites.root", getSite] };
const listId = { kind: "sharepoint.lists.list", from: ["sharepoint.lists.list"], parents: ["siteId"] };
const itemId = { kind: "sharepoint.items.list", from: ["sharepoint.items.list"], parents: ["siteId", "listId"] };

function check(ok: unknown): asserts ok {
  if (!ok) throw new Error("Invalid site read contract");
}

// webpart-get promises a single object but both examples wrap that object
// in value. Reject ambiguous or nested envelopes before the normal projection.
export function pagePart(row: unknown, expected: unknown) {
  if (!object(row) || !Object.hasOwn(row, "value")) return row;
  const part = row.value;
  if (Object.keys(row).length !== 1 || !object(part) || Object.hasOwn(part, "value") ||
    typeof expected !== "string" || part.id !== expected ||
    (part["@odata.type"] !== "#microsoft.graph.textWebPart" && part["@odata.type"] !== "#microsoft.graph.standardWebPart")) {
    throw new GraphError("provider_error");
  }
  return part;
}

export const libraryItem = "sharepoint.items.file";

export function checkLibrarySite(row: unknown, site: unknown, tenant?: string) {
  if (!object(row) || row.deleted != null || typeof site !== "string" || !tenant ||
      !identifiers.guid.safeParse(tenant).success) throw new GraphError("provider_error");
  const ids = row.sharepointIds;
  const [, collection, web] = site.toLowerCase().split(",");
  if (!object(ids) || typeof ids.tenantId !== "string" || ids.tenantId.toLowerCase() !== tenant.toLowerCase() ||
      typeof ids.siteId !== "string" || ids.siteId.toLowerCase() !== collection ||
      typeof ids.webId !== "string" || ids.webId.toLowerCase() !== web) throw new GraphError("provider_error");
}

export function sitePolicy(spec: ReadSpec, bound: Set<string>) {
  if (spec.op === libraryItem || spec.path === itemPath + "/driveItem" || spec.operationId === "sites.lists.items.GetDriveItem") {
    check(spec.op === libraryItem && spec.path === itemPath + "/driveItem" && spec.target === "sites" &&
      spec.method === "GET" && spec.version === "v1.0" && spec.scope === "Sites.Read.All" && spec.paging === "single" &&
      spec.operationId === "sites.lists.items.GetDriveItem" && spec.documentation === "driveitem-get" &&
      spec.localItem === true && !spec.skipSelect && !spec.filter && !spec.expandParent && !spec.produces && !spec.binary &&
      spec.ids?.["site-id"] === "siteId" && spec.ids["list-id"] === "listId" && spec.ids["listItem-id"] === "itemId" &&
      spec.args?.siteId === "siteId" && spec.args.listId === "guid" && spec.args.itemId === "listItemId" &&
      JSON.stringify(spec.consumes) === JSON.stringify({ siteId, listId, itemId }) &&
      JSON.stringify(spec.matchArgs) === JSON.stringify({ "sharepointIds.listId": "listId", "sharepointIds.listItemId": "itemId" }) &&
      JSON.stringify(spec.fields) === JSON.stringify({ name: "string", size: "number", createdDateTime: text, lastModifiedDateTime: text }));
  }
  if (spec.op === "sharepoint.pages.part") {
    check(spec.method === "GET" && spec.version === "v1.0" && spec.scope === "Sites.Read.All" &&
      spec.paging === "single" && spec.documentation === "webpart-get" &&
      spec.operationId === "v1.0:api/webpart-get.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/webParts/{}" &&
      spec.path === "/sites/{site-id}/pages/{page-id}/microsoft.graph.sitePage/webParts/{webpart-id}" &&
      spec.ids?.["webpart-id"] === "partId" && spec.args?.partId === "guid" && spec.fields.id === "guid" &&
      spec.consumes?.partId?.kind === "sharepoint.pages.parts" && !spec.produces);
  }
  // A search result only authorizes checking the full site identity again.
  if (Object.values(spec.consumes ?? {}).some(rule => rule.from.includes(search))) {
    check(spec.method === "GET" && spec.version === "v1.0" && spec.scope === "Sites.Read.All" && spec.op === getSite &&
      spec.operationId === "sites.site.GetSite" && spec.documentation === "site-get" &&
      spec.path === "/sites/{site-id}" && spec.paging === "single" && spec.tenantSite === true &&
      spec.consumes?.siteId?.kind === siteId.kind && spec.produces?.kind === siteId.kind && spec.produces.field === "id");
  }
  const lookup = spec.op === search || spec.path === "/sites" || "siteSearch" in spec;
  const title = spec.op === "sharepoint.items.title" || "listTitle" in spec || spec.path === itemPath && spec.fields.fields;
  if (!lookup && !title) return;
  check(spec.method === "GET" && spec.version === "v1.0" && spec.scope === "Sites.Read.All" &&
    !spec.skipSelect && !spec.skipTop && !spec.filter && !spec.expandParent && !spec.matchArgs);
  if (lookup) {
    check(!title && spec.siteSearch === true && spec.op === search && spec.tenantSite === true && spec.paging === "page" &&
      spec.path === "/sites" && spec.operationId === "sites.site.ListSite" && spec.documentation === "site-search" &&
      spec.args?.query === "text" && !spec.consumes && spec.produces?.kind === siteId.kind && spec.produces.field === "id" &&
      JSON.stringify(spec.fields) === JSON.stringify({ id: "siteId", displayName: text, name: text, lastModifiedDateTime: text }));
    bound.add("query");
    return;
  }
  check(spec.listTitle === true && spec.op === "sharepoint.items.title" && spec.paging === "single" &&
    spec.path === itemPath && spec.operationId === "sites.lists.GetItems" && spec.documentation === "listitem-get" &&
    !spec.produces && spec.ids?.["site-id"] === "siteId" && spec.ids["list-id"] === "listId" &&
    spec.ids["listItem-id"] === "itemId" && spec.args?.siteId === "siteId" && spec.args.listId === "guid" &&
    spec.args.itemId === "listItemId" && JSON.stringify(spec.consumes) === JSON.stringify({ siteId, listId, itemId }) &&
    JSON.stringify(spec.fields) === JSON.stringify({ id: "listItemId", fields: { Title: { nullable: "string" } } }));
}
