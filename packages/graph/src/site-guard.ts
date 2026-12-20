import { z } from "zod";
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

export function sitePolicy(spec: ReadSpec, bound: Set<string>) {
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
