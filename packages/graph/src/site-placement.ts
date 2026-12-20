import type { ReadSpec } from "./contracts.ts";
import type { Consumes } from "./references.ts";
import { GraphError, object } from "./mail.ts";
import { identifiers } from "./projection.ts";
import { pagePart } from "./site-guard.ts";

const prefix = "sharepoint.pages.";
const vertical = prefix + "verticalPartAtIndex";
const column = prefix + "columnPartAtIndex";
const locate = "/getPositionOfWebPart";
const canvas = "/sites/{site-id}/pages/{page-id}/microsoft.graph.sitePage/canvasLayout/";
const section = "horizontalSections/{section-id}/columns/{column-id}";
const suffix = "/webparts/{webpart-index}";
const pages = {
  method: "GET", effect: "read", scope: "Sites.Read.All", revision: "1", version: "v1.0", topic: "sharepoint.pages",
  source: "SharePoint", target: "sites", paging: "single", skipSelect: true,
} as const;
const page = {
  args: { siteId: "siteId", pageId: "guid" }, ids: { "site-id": "siteId", "page-id": "pageId" },
  consumes: { siteId: { kind: "sharepoint.site", from: ["sharepoint.sites.get"] },
    pageId: { kind: prefix + "articles", from: [prefix + "articles"], parents: ["siteId"] } },
} as const;
const inColumn = {
  args: { ...page.args, sectionId: "id", columnId: "id" },
  ids: { ...page.ids, "section-id": "sectionId", "column-id": "columnId" },
  consumes: { ...page.consumes,
    sectionId: { kind: prefix + "sections", from: [prefix + "sections"], parents: ["siteId", "pageId"] },
    columnId: { kind: prefix + "columns", from: [prefix + "columns"], parents: ["siteId", "pageId", "sectionId"] } },
} as const;
const text = { optional: { nullable: "string" } } as const;
const position = { webPartIndex: "number", isInVerticalSection: "boolean" } as const;
const pins = [false, true].flatMap(isColumn => {
  const container = isColumn ? inColumn : page;
  const parents = Object.keys(container.args);
  const path = canvas + (isColumn ? section : "verticalSection") + suffix;
  const wire = path.replace(/\{[\w-]+\}/g, "{}");
  const kind = prefix + (isColumn ? "columnParts" : "verticalParts");
  const op = isColumn ? column : vertical;
  return [
    { ...pages, path, op, ids: container.ids, args: { ...container.args, partId: "guid", index: "integer" },
      consumes: { ...container.consumes, partId: { kind, from: [kind], parents } }, produces: { field: "id", kind: op },
      operationId: "v1.0:api/webpart-get.md#GET " + wire, documentation: "webpart-get",
      fields: { id: "id", webPartIndex: "number", kind: "string", data: { optional: { nullable: { title: text, dataVersion: text } } } } },
    { ...pages, path: path + locate, op: prefix + (isColumn ? "columnPositionAtIndex" : "verticalPositionAtIndex"),
      ids: container.ids, args: { ...container.args, partId: "id" },
      consumes: { ...container.consumes, partId: { kind: op, from: [op], parents } },
      operationId: "v1.0:api/webpart-getposition.md#GET " + wire + locate, documentation: "webpart-getposition",
      fields: isColumn ? { ...position, horizontalSectionId: "number", columnId: "number" } as const : position },
  ] as const;
});
export function placementSpecs() { return structuredClone(pins); }

// Only the two exact column contracts have four parent receipts plus a part.
export type ColumnPlacement = "sharepoint.pages.columnPartAtIndex" | "sharepoint.pages.columnPositionAtIndex";
export function columnConsumers(op: string, consumes: Consumes) {
  const pin = pins.find(p => p.op === op && "columnId" in p.consumes);
  return !!pin && JSON.stringify(pin.consumes) === JSON.stringify(consumes);
}

export function placementPolicy(spec: ReadSpec, bound: Set<string>) {
  const pin = pins.find(p => p.op === spec.op);
  if (!pin && !spec.path.includes("{webpart-index}") && ![column, vertical].includes(spec.produces?.kind ?? "") &&
      !Object.values(spec.consumes ?? {}).some(c => c.from.includes(column) || c.from.includes(vertical))) return;
  const { label: _label, description: _description, example: _example, terms: _terms, ...wire } = spec;
  if (!pin || Object.keys(wire).length !== Object.keys(pin).length ||
      !Object.entries(pin).every(([key, value]) => JSON.stringify(Reflect.get(wire, key)) === JSON.stringify(value))) {
    throw new Error("Invalid indexed page contract");
  }
  bound.add("partId");
  const detail = pin.documentation === "webpart-get";
  if (detail) bound.add("index");
  return { column: "columnId" in pin.consumes, maximumIndex: 9, receipt: "index_guid",
    verifyBeforeAndAfter: detail ? undefined : pin.consumes.partId.kind };
}
type Placement = NonNullable<ReturnType<typeof placementPolicy>>;
type Row = Record<string, unknown>;

export function placementIndex(policy: Placement, args: Row) {
  if (policy.column && ![args.sectionId, args.columnId].every(id =>
    typeof id === "string" && /^(0|[1-9]\d{0,8})$/.test(id))) throw new GraphError("invalid_arguments");
  if (!policy.verifyBeforeAndAfter) return String(args.index);
  const value = args.partId;
  if (typeof value !== "string" || !/^\d_/.test(value) || !identifiers.guid.safeParse(value.slice(2)).success) {
    throw new GraphError("invalid_arguments");
  }
  return value.slice(0, 1);
}

function checkedPart(raw: unknown, expected: unknown) {
  const row = pagePart(raw, expected);
  if (!object(row) || row.id !== expected || Object.hasOwn(row, "@odata.nextLink") || Object.hasOwn(row, "@odata.deltaLink") ||
      Object.keys(row).some(key => key !== "id" && key.toLowerCase() === "id") ||
      (row["@odata.type"] !== "#microsoft.graph.textWebPart" && row["@odata.type"] !== "#microsoft.graph.standardWebPart")) {
    throw new GraphError("provider_error");
  }
  return row;
}

// An index alone is unstable. Re-read its occupant through the exact detail
// right that issued the sealed index + GUID, on both sides of the position GET.
export function placementBoundary(policy: Placement, args: Row, url: URL) {
  const authority = policy.verifyBeforeAndAfter;
  if (!authority) return;
  const expected = String(args.partId).slice(2);
  if (!url.href.endsWith(locate)) throw new GraphError("invalid_arguments");
  const probe = url.href.slice(0, -locate.length);
  return { authority, args, peer: false as const, adapter: {
    async probe(_args: Row, get: (url: string) => Promise<Row>) {
      const row = checkedPart(await get(probe), expected);
      return JSON.stringify([row.id, row["@odata.type"]]);
    },
  } };
}

export function placementRow(policy: Placement, args: Row, row: unknown) {
  if (!policy.verifyBeforeAndAfter) {
    const part = checkedPart(row, args.partId);
    const standard = part["@odata.type"] === "#microsoft.graph.standardWebPart";
    return { id: args.index + "_" + args.partId, webPartIndex: args.index, kind: standard ? "standard" : "text",
      ...(standard && { data: part.data }) };
  }
  const location = ["horizontalSectionId", "columnId", "isInVerticalSection"];
  if (!object(row) || Object.hasOwn(row, "value") || row.isInVerticalSection !== !policy.column ||
      Object.keys(row).some(key => key.toLowerCase() === "id" ||
        location.some(name => name !== key && name.toLowerCase() === key.toLowerCase())) ||
      (policy.column ? row.horizontalSectionId !== Number(args.sectionId) || row.columnId !== Number(args.columnId)
        : row.horizontalSectionId != null || row.columnId != null)) throw new GraphError("provider_error");
  // The resource declares webPartIndex, while both method examples use webpartIndex.
  const keys = Object.keys(row).filter(k => k.toLowerCase() === "webpartindex");
  const key = keys[0];
  const index = Number(placementIndex(policy, args));
  if (keys.length !== 1 || (key !== "webPartIndex" && key !== "webpartIndex") || row[key] !== index) {
    throw new GraphError("provider_error");
  }
  return { ...row, webPartIndex: index };
}
