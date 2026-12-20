import { z } from "zod";
import type { Arg, ReadSpec } from "./contracts.ts";
import { groupMembershipProbe } from "./group-mail.ts";
import { GraphError, id, object } from "./mail.ts";
import type { Fields } from "./projection.ts";
import type { Consumes } from "./references.ts";
import { checkLibrarySite } from "./site-guard.ts";

type Target = "groups" | "sites" | "me";
const kinds = ["notebooks", "sectionGroups", "sections", "pages"] as const;
type Kind = typeof kinds[number];
type Location = {
  target: Target; prefix: string; args: Record<string, Arg>; ids: Record<string, string>;
  consumes: Consumes; example: Record<string, string>;
};
const guid = "11111111-1111-4111-8111-111111111111";
const groupLookup = "mail.groups.memberships";
const siteLookup = "sharepoint.sites.get";
export const topics = { me: "onenote.accessible", groups: "onenote.groupBooks", sites: "onenote.siteBooks" };
const locations: Location[] = [
  { target: "groups", prefix: "/groups/{group-id}", args: { groupId: "guid" }, ids: { "group-id": "groupId" },
    consumes: { groupId: { kind: "mail.group", from: [groupLookup] } }, example: { groupId: guid } },
  { target: "sites", prefix: "/sites/{site-id}", args: { siteId: "siteId" }, ids: { "site-id": "siteId" },
    consumes: { siteId: { kind: "sharepoint.site", from: [siteLookup] } }, example: { siteId: "example.sharepoint.com," + guid + "," + guid } },
  { target: "me", prefix: "/me", args: {}, ids: {}, consumes: {}, example: {} },
];
const resources = {
  notebooks: ["notebook-id", "notebookId", "notebook", "notebook-get"],
  sectionGroups: ["sectionGroup-id", "sectionGroupId", "sectionGroup", "sectiongroup-get"],
  sections: ["onenoteSection-id", "sectionId", "section", "onenotesection-get"],
  pages: ["onenotePage-id", "pageId", "page", "page-get"],
} as const;
const routes: readonly [string, Kind, string, string, Kind?][] = [
  ["notebooks", "notebooks", "ListNotebooks", "onenote-list-notebooks"],
  ["sectionGroups", "sectionGroups", "ListSectionGroups", "onenote-list-sectiongroups"],
  ["sections", "sections", "ListSections", "onenote-list-sections"],
  ["pages", "pages", "ListPages", "onenote-list-pages"],
  ["notebookGroups", "sectionGroups", "notebooks.ListSectionGroups", "notebook-list-sectiongroups", "notebooks"],
  ["notebookSections", "sections", "notebooks.ListSections", "notebook-list-sections", "notebooks"],
  ["childGroups", "sectionGroups", "sectionGroups.ListSectionGroups", "sectiongroup-list-sectiongroups", "sectionGroups"],
  ["groupSections", "sections", "sectionGroups.ListSections", "sectiongroup-list-sections", "sectionGroups"],
  ["sectionPages", "pages", "sections.ListPages", "section-list-pages", "sections"],
];
const parentName = { displayName: "string" } as const;
const content: Record<Kind, Fields> = {
  notebooks: { ...parentName, isShared: "boolean" },
  sectionGroups: { ...parentName, parentNotebook: parentName, parentSectionGroup: { nullable: parentName } },
  sections: { ...parentName, parentNotebook: parentName, parentSectionGroup: { nullable: parentName } },
  pages: { title: { nullable: "string" }, parentNotebook: parentName, parentSection: parentName },
};
const base = { source: "OneNote", scope: "Notes.Read.All", revision: "1", method: "GET", version: "v1.0",
  effect: "read", paging: "page", pagingKey: "$skip" } as const;
export const recentSegment = "getRecentNotebooks(includePersonalNotebooks={includePersonalNotebooks})";
const recent = {
  ...base, op: "onenote.me.recent", target: "me", operationId: "me.onenote.notebooks.getRecentNotebooks",
  path: "/me/onenote/notebooks/" + recentSegment, documentation: "notebook-getrecentnotebooks", skipSelect: true,
  args: { includePersonalNotebooks: "boolean" }, example: { includePersonalNotebooks: false, limit: 5 },
  fields: { displayName: "string" },
} as const;

function descriptors({ target, prefix, args, ids, consumes, example }: Location) {
  const root = prefix + "/onenote/";
  const op = "onenote." + target + ".";
  const source = target + ".onenote.";
  function selector(kind: Kind) {
    const [slot, key, name] = resources[kind];
    return { path: root + kind + "/{" + slot + "}", args: { ...args, [key]: "id" as const },
      ids: { ...ids, [slot]: key }, example: { ...example, [key]: "1-example" },
      consumes: { ...consumes, [key]: { kind: op + name, from: [op + kind], parents: Object.keys(args) } } };
  }
  const items = target === "me" ? [] : kinds.map(kind => {
    const [, , name, documentation] = resources[kind];
    return { ...base, target, ...selector(kind), op: op + name, operationId: source + "Get" + kind[0]?.toUpperCase() + kind.slice(1),
      documentation, paging: "single" as const, pagingKey: undefined,
      fields: { id: "id" as const, ...content[kind], createdDateTime: "string" as const, lastModifiedDateTime: "string" as const } };
  });
  const lists = routes.flatMap(([name, kind, operation, documentation, parent]) => {
    if (target === "me" && (parent || kind === "notebooks")) return [];
    const origin = parent ? selector(parent) : { path: prefix + "/onenote", args, ids, consumes, example };
    const produces = !parent && target !== "me";
    const fields: Fields = { ...(produces && { id: "id" }), ...content[kind], lastModifiedDateTime: "string" };
    const link = parent === "notebooks" ? "parentNotebook" : parent === "sectionGroups" ? "parentSectionGroup" : "parentSection";
    return [{ ...base, target, op: op + name, operationId: source + operation, documentation, fields,
      path: origin.path + "/" + kind, example: { ...origin.example, limit: 5 },
      ...(target !== "me" && { args: origin.args, ids: origin.ids, consumes: origin.consumes }),
      ...(produces && { produces: { field: "id", kind: op + resources[kind][2] } }),
      ...(parent && { matchArgs: { [link + ".id"]: resources[parent][1] } }) }];
  });
  return [...lists, ...items];
}
const specs = [...locations.flatMap(descriptors), recent];
const mediaSpecs = locations.flatMap(({ target, prefix, args, ids, consumes, example }) => {
  if (target === "me") return [];
  const op = "onenote." + target + ".";
  const common = {
    source: "OneNote", scope: "Notes.Read.All", revision: "1", method: "GET", version: "v1.0", target,
    effect: "read", paging: "single",
    consumes: { ...consumes, pageId: { kind: op + "page", from: [op + "pages"], parents: Object.keys(args) } },
  } as const;
  const pageArgs = { ...args, pageId: "id" } as const;
  const sample = { ...example, pageId: "1-page" };
  return [
    { ...common, op: op + "text", binary: "noteLocationText", operationId: target + ".onenote.GetPagesContent",
      path: prefix + "/onenote/pages/{onenotePage-id}/content", documentation: "page-get",
      args: pageArgs, ids: { ...ids, "onenotePage-id": "pageId" }, example: sample, fields: { text: "string" } },
    { ...common, op: op + "resource", binary: "noteLocationResource", operationId: target + ".onenote.GetResourcesContent",
      path: prefix + "/onenote/resources/{onenoteResource-id}/content", documentation: "resource-get", ids,
      args: { ...pageArgs, index: "integer", image: "boolean" }, example: { ...sample, index: 1, image: false },
      fields: { mediaType: "string", text: "string", base64: "string" } },
  ] as const;
});

export function locationMediaSpecs() {
  return structuredClone(mediaSpecs);
}

export function locationSpecs() {
  return structuredClone(specs);
}

type Row = Record<string, unknown>;
const siteHelper = {
  version: "v1.0", method: "GET", path: "/sites/{site-id}", operationId: "sites.site.GetSite", scope: "Sites.Read.All",
  documentation: "site-get", authority: siteLookup, select: ["id", "sharepointIds", "isPersonalSite"], body: null,
} as const;
async function verifySite(args: Row, get: (url: string) => Promise<Row>) {
  if (typeof args.siteId !== "string" || typeof args.tenant !== "string") throw new GraphError("unavailable");
  const url = new URL("https://graph.microsoft.com/v1.0/sites/" + encodeURIComponent(args.siteId));
  url.searchParams.set("$select", siteHelper.select.join(","));
  const row = await get(url.href);
  if (row.id !== args.siteId || row.isPersonalSite !== false || "@odata.nextLink" in row ||
      "@odata.deltaLink" in row) throw new GraphError("provider_error");
  checkLibrarySite(row, args.siteId, args.tenant);
  return args.siteId;
}

export function noteLocation(spec: ReadSpec) {
  if (!/^onenote\.(?:groups|sites|me)\./.test(spec.op) &&
      !/^\/(?:groups|sites|users)\/[^/]+\/onenote\b/i.test(spec.path) &&
      !/^\/me\/onenote\/(?:sectionGroups|sections|pages|notebooks\/getRecentNotebooks.*)$/.test(spec.path) &&
      !Object.values(spec.consumes ?? {}).some(r => /^onenote\.(?:groups|sites|me)\./.test(r.kind)) &&
      !/^onenote\.(?:groups|sites|me)\./.test(spec.produces?.kind ?? "")) return;
  const expected = specs.find(s => s.op === spec.op) ?? mediaSpecs.find(s => s.op === spec.op);
  const { topic, label: _label, terms: _terms, description: _description, ...wire } = spec;
  if (!expected || topic !== topics[expected.target] ||
      Object.keys(wire).length !== Object.keys(expected).length ||
      Object.entries(expected).some(([key, val]) => JSON.stringify(Reflect.get(wire, key)) !== JSON.stringify(val))) {
    throw new Error("Invalid OneNote location contract");
  }
  const members = spec.target === "groups" ? groupMembershipProbe(spec.operationId) : undefined;
  const site = spec.target === "sites";
  const expand = Object.keys(spec.fields).filter(key => key.startsWith("parent"));
  // Parent expansions default to just id, displayName and self. Explicitly
  // request the notebook role and sharing flag without any link fields.
  const query = expand.map(key => key === "parentNotebook" ? "parentNotebook(select=id,displayName,userRole,isShared)"
    : key + "(select=id,displayName)").join(",") || undefined;
  return {
    query, recent: spec.op === recent.op, detail: spec.paging === "single", expand,
    helpers: site ? [{ ...siteHelper, consumer: spec.operationId }] : members?.helpers,
    boundary: site ? { authority: siteLookup, adapter: { probe: verifySite } } :
      members ? { authority: groupLookup, adapter: members } : undefined,
  };
}

const timestamp = z.iso.datetime({ offset: true });
function plain(value: unknown) {
  if (typeof value !== "string" || value.length > 255 || !value.trim()) return false;
  return !/[<>[\]\\\x60*\p{Cc}\p{Cf}\p{Cs}\p{Default_Ignorable_Code_Point}]|~~|_.*_|^\s*(?:#+|[-+]|\d+[.)])\s/u.test(value) &&
    !/(?:https?|data|javascript|file|mailto|onenote|ftp|tel):|\/\/|www\.|[\p{L}\d-]+\.\p{L}{2,}\b/iu.test(value);
}

// IDs and roles used to verify parent relationships never enter the projection.
export function verifyNoteLocation(row: unknown, policy: { expand: readonly string[]; recent: boolean; detail: boolean }) {
  const page = policy.expand.includes("parentSection");
  if (!object(row) || (page ? row.title !== null && !plain(row.title) : !plain(row.displayName))) {
    throw new GraphError("provider_error");
  }
  if (policy.recent) return;
  if (!timestamp.safeParse(row.lastModifiedDateTime).success || policy.detail && !timestamp.safeParse(row.createdDateTime).success) {
    throw new GraphError("provider_error");
  }
  const book = policy.expand.length ? row.parentNotebook : row;
  if (!object(book) || !plain(book.displayName) || typeof book.isShared !== "boolean" ||
      typeof book.userRole !== "string" || !["Owner", "Reader", "Contributor"].includes(book.userRole) ||
      book.userRole !== "Owner" && !book.isShared) throw new GraphError("provider_error");
  for (const key of policy.expand) {
    const parent = row[key];
    if (key === "parentSectionGroup" && parent === null) continue;
    if (!object(parent) || typeof parent.id !== "string" || !id.test(parent.id) || !plain(parent.displayName)) {
      throw new GraphError("provider_error");
    }
  }
}
