import type { ReadSpec } from "./contracts.ts";
import { GraphError, object } from "./mail.ts";

const site = "/sites/{site-id}";
const list = site + "/lists/{list-id}";
const item = list + "/items/{listItem-id}";
const siteId = { kind: "sharepoint.site", from: ["sharepoint.sites.get"] };
const ref = (kind: string, ...parents: string[]) => ({ kind, from: [kind], parents: ["siteId", ...parents] });
const listId = ref("sharepoint.lists.list");
const pageId = ref("sharepoint.pages.articles");
const base = {
  method: "GET", effect: "read", scope: "Sites.Read.All", revision: "1", version: "v1.0",
  source: "SharePoint", target: "sites", paging: "single",
  args: { siteId: "siteId" }, ids: { "site-id": "siteId" }, consumes: { siteId },
} as const;
const inList = {
  ...base, args: { ...base.args, listId: "guid" }, ids: { ...base.ids, "list-id": "listId" },
  consumes: { siteId, listId },
} as const;
const text = { optional: { nullable: "string" } } as const;
const number = { optional: { nullable: "number" } } as const;
const progress = {
  id: "siteOperationId", status: "string", type: text, percentageComplete: number,
  createdDateTime: text, lastActionDateTime: text,
} as const;
const format = {
  id: "guid", name: "string", displayName: text,
  number: { optional: { nullable: { decimalPlaces: text, displayAs: text, minimum: number, maximum: number } } },
  dateTime: { optional: { nullable: { displayAs: text, format: text } } },
  currency: { optional: { nullable: { locale: text } } },
} as const;
const title = { lastModifiedDateTime: "string", fields: { Title: { nullable: "string" } } } as const;
const parts = {
  ...base, topic: "sharepoint.pages", paging: "page", skipSelect: true, skipTop: true,
  documentation: "sitepage-getwebpartsbyposition",
  fields: { kind: "string", data: { optional: { nullable: { title: text, dataVersion: text } } } },
  ids: { ...base.ids, "page-id": "pageId" }, args: { ...base.args, pageId: "guid" }, consumes: { siteId, pageId },
} as const;
const siteOps = "sharepoint.sites.operations";
const listOps = "sharepoint.lists.operations";
const slot = "richLongRunningOperation-id";
const pins = [
  { ...base, topic: "sharepoint.sites", op: siteOps, path: site + "/operations", paging: "page",
    operationId: "sites.ListOperations", documentation: "site-list-operations", fields: progress,
    produces: { field: "id", kind: siteOps } },
  { ...inList, topic: "sharepoint.lists", op: listOps, path: list + "/operations", paging: "page",
    operationId: "sites.lists.ListOperations", documentation: "list-list-operations", fields: progress,
    produces: { field: "id", kind: listOps } },
  { ...base, topic: "sharepoint.sites", op: "sharepoint.sites.operation", path: site + "/operations/{" + slot + "}",
    operationId: "sites.GetOperations", documentation: "richlongrunningoperation-get", fields: progress,
    ids: { ...base.ids, [slot]: "operationId" }, args: { ...base.args, operationId: "siteOperationId" },
    consumes: { siteId, operationId: ref(siteOps) } },
  { ...inList, topic: "sharepoint.lists", op: "sharepoint.lists.operation", path: list + "/operations/{" + slot + "}",
    operationId: "sites.lists.GetOperations", documentation: "richlongrunningoperation-get", fields: progress,
    ids: { ...inList.ids, [slot]: "operationId" }, args: { ...inList.args, operationId: "siteOperationId" },
    consumes: { siteId, listId, operationId: ref(listOps, "listId") } },
  { ...base, topic: "sharepoint.columns", op: "sharepoint.columns.siteFormat", path: site + "/columns/{columnDefinition-id}",
    operationId: "sites.GetColumns", documentation: "columndefinition-get", fields: format,
    ids: { ...base.ids, "columnDefinition-id": "columnId" }, args: { ...base.args, columnId: "guid" },
    consumes: { siteId, columnId: ref("sharepoint.columns.site") } },
  { ...inList, topic: "sharepoint.columns", op: "sharepoint.columns.listFormat", path: list + "/columns/{columnDefinition-id}",
    operationId: "sites.lists.GetColumns", documentation: "columndefinition-get", fields: format,
    ids: { ...inList.ids, "columnDefinition-id": "columnId" }, args: { ...inList.args, columnId: "guid" },
    consumes: { siteId, listId, columnId: ref("sharepoint.columns.list", "listId") } },
  { ...inList, topic: "sharepoint.items", op: "sharepoint.items.titles", path: list + "/items",
    operationId: "sites.lists.ListItems", documentation: "listitem-list", fields: title,
    paging: "page", skipSelect: true, skipTop: true },
  { ...inList, topic: "sharepoint.versions", op: "sharepoint.versions.title", path: item + "/versions/{listItemVersion-id}",
    operationId: "sites.lists.items.GetVersions", documentation: "listitemversion-get", fields: { id: "versionId", ...title },
    ids: { ...inList.ids, "listItem-id": "itemId", "listItemVersion-id": "versionId" },
    args: { ...inList.args, itemId: "listItemId", versionId: "versionId" },
    consumes: { siteId, listId, itemId: ref("sharepoint.items.list", "listId"),
      versionId: ref("sharepoint.versions.list", "listId", "itemId") } },
  // The two references spell the cast differently. Neither authorizes the other.
  { ...parts, op: "sharepoint.pages.verticalPartsAt", path: site + "/pages/{page-id}/microsoft.graph.sitepage/getWebPartsByPosition",
    operationId: "v1.0:api/sitepage-getwebpartsbyposition.md#GET /sites/{}/pages/{}/microsoft.graph.sitepage/getWebPartsByPosition" },
  { ...parts, op: "sharepoint.pages.columnPartsAt", version: "beta",
    path: site + "/pages/{page-id}/microsoft.graph.sitePage/getWebPartsByPosition",
    operationId: "beta:api/sitepage-getwebpartsbyposition.md#GET /sites/{}/pages/{}/microsoft.graph.sitePage/getWebPartsByPosition",
    args: { ...parts.args, sectionId: "id", columnId: "id" },
    consumes: { siteId, pageId, sectionId: ref("sharepoint.pages.sections", "pageId"),
      columnId: ref("sharepoint.pages.columns", "pageId", "sectionId") } },
] as const;
export function siteNavigationSpecs() { return structuredClone(pins); }

export function siteNavigationPolicy(spec: ReadSpec, bound: Set<string>) {
  const pin = pins.find(p => p.op === spec.op);
  if (!pin && !spec.path.endsWith("/getWebPartsByPosition") && !spec.path.includes("{" + slot + "}") &&
      spec.produces?.kind !== siteOps && spec.produces?.kind !== listOps &&
      spec.fields.id !== "siteOperationId" && !Object.values(spec.args ?? {}).includes("siteOperationId") &&
      !Object.values(spec.consumes ?? {}).some(r => r.from.includes(siteOps) || r.from.includes(listOps)) &&
      !(spec.target === "sites" && spec.fields.fields && spec.path !== item)) return;
  const { label: _label, description: _description, example: _example, terms: _terms, ...wire } = spec;
  if (!pin || Object.keys(wire).length !== Object.keys(pin).length ||
      !Object.entries(pin).every(([key, value]) => JSON.stringify(Reflect.get(wire, key)) === JSON.stringify(value))) {
    throw new Error("Invalid site navigation");
  }
  if (pin.op === "sharepoint.items.titles" || pin.op === "sharepoint.versions.title") return { expand: "fields(select=Title)" };
  if (pin.op === "sharepoint.pages.verticalPartsAt") return { vertical: true };
  if (pin.op === "sharepoint.pages.columnPartsAt") {
    bound.add("sectionId");
    bound.add("columnId");
    return { position: { horizontalSectionId: "sectionId", columnId: "columnId" } };
  }
}

type Navigation = NonNullable<ReturnType<typeof siteNavigationPolicy>>;

export function siteNavigationQuery(nav: Navigation, url: URL, args: Record<string, unknown>) {
  if (nav.expand) url.searchParams.set("$expand", nav.expand);
  if (nav.vertical) url.searchParams.set("isInVerticalSection", "true");
  for (const [name, key] of Object.entries(nav.position ?? {})) {
    const id = args[key];
    if (typeof id !== "string" || !/^(0|[1-9]\d{0,8})$/.test(id)) throw new GraphError("invalid_arguments");
    url.searchParams.set(name, id);
  }
}

export function siteNavigationRow(nav: Navigation, row: unknown) {
  if (!object(row)) throw new GraphError("provider_error");
  if (nav.expand) {
    if (!object(row.fields) || !Object.hasOwn(row.fields, "Title") ||
        Object.keys(row.fields).some(key => key !== "Title" && key.toLowerCase() === "title")) throw new GraphError("provider_error");
    return row;
  }
  switch (row["@odata.type"]) {
    case "#microsoft.graph.textWebPart": return { kind: "text" };
    case "#microsoft.graph.standardWebPart": return { kind: "standard", data: row.data };
    default: throw new GraphError("provider_error");
  }
}
