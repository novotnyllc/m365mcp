import type { ReadSpec } from "./contracts.ts";
import type { Consumes } from "./references.ts";
import { groupMembershipProbe } from "./group-mail.ts";
import { GraphError, object } from "./mail.ts";
import { checkLibrarySite } from "./site-guard.ts";

const owner = "mail.groups.memberships";
const root = "sharepoint.groupSite.root";
const groupRoot = "/groups/{group-id}/sites/root";
const ownerId = { kind: "mail.group", from: [owner] };
const site = "/sites/{site-id}";
const store = site + "/termStore";
const group = store + "/groups/{group-id}";
const set = store + "/sets/{set-id}";
const term = set + "/terms/{term-id}";
const siteArgs = { siteId: "siteId" } as const;
const siteIds = { "site-id": "siteId" };
const groupIds = { ...siteIds, "group-id": "groupId" };
const setIds = { ...siteIds, "set-id": "setId" };
const termIds = { ...setIds, "term-id": "termId" };
const names = [{ name: "string", languageTag: "string" }] as const;
const labels = { id: "guid", labels: [{ name: "string", languageTag: "string", isDefault: "boolean" }] } as const;
const groupFields = { id: "guid", displayName: "string", scope: "string" } as const;
const setFields = { id: "guid", localizedNames: names } as const;
const common = {
  method: "GET", effect: "read", revision: "1", version: "v1.0", source: "SharePoint", paging: "single",
} as const;
const groupSite = {
  ...common, op: root, topic: "sharepoint.groupSite", target: "groups", scope: "Sites.Read.All",
  path: groupRoot, operationId: "v1.0:api/site-get.md#GET /groups/{}/sites/root", documentation: "site-get",
  args: { ownerId: "guid" }, ids: { "group-id": "ownerId" }, consumes: { ownerId },
  fields: { id: "siteId", displayName: "string" }, tenantSite: true, produces: { field: "id", kind: root },
} as const;

function vocabulary(owned: boolean) {
  const topic = owned ? "sharepoint.groupSite" : "sharepoint.localTerms";
  const prefix = topic + ".";
  const base = { ...common, topic, target: "sites", scope: "TermStore.Read.All" } as const;
  const siteKeys = owned ? ["ownerId", "siteId"] : ["siteId"];
  const args: { ownerId: "guid"; siteId: "siteId" } | { siteId: "siteId" } = owned ? { ownerId: "guid" as const, ...siteArgs } : siteArgs;
  const consumes: Consumes = owned ? { ownerId, siteId: { kind: root, from: [root], parents: ["ownerId"] } } :
    { siteId: { kind: "sharepoint.site", from: ["sharepoint.sites.get"] } };
  const produce = (name: string) => ({ field: "id", kind: prefix + name });
  const ref = (name: string, ...parents: string[]) => ({ kind: prefix + name, from: [prefix + name], parents: [...siteKeys, ...parents] });
  const inGroup = { args: { ...args, groupId: "guid" }, consumes: { ...consumes, groupId: ref("group") } } as const;
  const inSet = { args: { ...inGroup.args, setId: "guid" },
    consumes: { ...inGroup.consumes, setId: ref("set", "groupId") } } as const;
  const inTerm = { args: { ...inSet.args, termId: "guid" }, consumes: { ...inSet.consumes,
    termId: { ...ref("terms", "groupId", "setId"), from: [prefix + "terms", prefix + "children"] } } } as const;
  return [
    { ...base, op: prefix + "languages", args, ids: siteIds, consumes, path: store,
      operationId: "sites.GetTermStore", documentation: "termstore-store-get", fields: { defaultLanguageTag: "string" } },
    { ...base, op: prefix + "groups", args: { ...args, name: "text" }, ids: siteIds, consumes,
      path: store + "/groups", operationId: "sites.termStore.ListGroups", documentation: "termstore-list-groups",
      paging: "page", filter: { field: "displayName", op: "eq", arg: "name" }, fields: groupFields, produces: produce("groups") },
    { ...base, op: prefix + "group", args: inGroup.args, ids: groupIds, consumes: { ...consumes, groupId: ref("groups") },
      path: group, operationId: "sites.termStore.GetGroups", documentation: "termstore-group-get",
      fields: groupFields, produces: produce("group") },
    { ...base, op: prefix + "sets", ...inGroup, ids: groupIds, path: group + "/sets", paging: "page",
      operationId: "sites.termStore.groups.ListSets", documentation: "termstore-group-list-sets",
      fields: setFields, produces: produce("sets") },
    { ...base, op: prefix + "set", args: inSet.args, ids: setIds, consumes: { ...inGroup.consumes, setId: ref("sets", "groupId") },
      path: set, operationId: "sites.termStore.GetSets", documentation: "termstore-set-get", termSet: true,
      matchArgs: { "parentGroup.id": "groupId" }, fields: setFields, produces: produce("set") },
    { ...base, op: prefix + "terms", ...inSet, ids: setIds, path: set + "/children", paging: "page",
      operationId: "sites.termStore.sets.ListChildren", documentation: "termstore-term-list-children",
      fields: labels, produces: produce("terms") },
    { ...base, op: prefix + "children", ...inTerm, ids: termIds, path: term + "/children", paging: "page",
      operationId: "sites.termStore.sets.terms.ListChildren", documentation: "termstore-term-list-children",
      fields: labels, produces: produce("terms") },
    { ...base, op: prefix + "term", ...inTerm, ids: termIds, path: term, operationId: "sites.termStore.sets.GetTerms",
      documentation: "termstore-term-get", fields: labels },
    { ...base, op: prefix + "groupTerm", ...inTerm, ids: { ...groupIds, ...termIds },
      path: group + "/sets/{set-id}/terms/{term-id}", operationId: "sites.termStore.groups.sets.GetTerms",
      documentation: "termstore-term-get", fields: labels },
    { ...base, op: prefix + "relations", ...inSet, ids: setIds, path: set + "/relations", paging: "page",
      operationId: "sites.termStore.sets.ListRelations", documentation: "termstore-term-list-relations",
      fields: { relationship: "string" } },
    { ...base, op: prefix + "termRelations", ...inTerm, ids: termIds, path: term + "/relations", paging: "page",
      operationId: "sites.termStore.sets.terms.ListRelations", documentation: "termstore-term-list-relations",
      fields: { relationship: "string" } },
  ] as const;
}
const pins = [groupSite, ...vocabulary(true), ...vocabulary(false)] as const;
export function vocabularySpecs() { return structuredClone(pins); }

export function vocabularyConsumers(op: string, consumes: Consumes) {
  const pin = pins.find(p => p.op === op && "ownerId" in p.consumes && "termId" in p.consumes);
  return !!pin && JSON.stringify(pin.consumes) === JSON.stringify(consumes);
}

const expand = "parentGroup($select=id,scope,parentSiteId)";
export function vocabularyPolicy(spec: ReadSpec, bound: Set<string>) {
  const reserved = (op?: string) => op?.startsWith("sharepoint.groupSite.") || op?.startsWith("sharepoint.localTerms.");
  if (!reserved(spec.op) && !reserved(spec.produces?.kind) && spec.path !== groupRoot &&
      !Object.values(spec.consumes ?? {}).some(c => reserved(c.kind) || c.from.some(reserved))) return;
  const pin = pins.find(p => p.op === spec.op);
  const { label: _label, description: _description, example: _example, terms: _terms, ...wire } = spec;
  if (!pin || Object.keys(wire).length !== Object.keys(pin).length ||
      !Object.entries(pin).every(([key, value]) => JSON.stringify(Reflect.get(wire, key)) === JSON.stringify(value))) {
    throw new Error("Invalid site vocabulary contract");
  }
  const keys = Object.keys(pin.consumes);
  for (const key of keys) bound.add(key);
  const owned = "ownerId" in pin.consumes;
  const action = pin.op.slice(pin.topic.length + 1);
  const context = action === "root" ? undefined : {
    authority: owned ? root : "sharepoint.sites.get", path: owned ? groupRoot : site, select: "id,sharepointIds",
    scope: "Sites.Read.All", version: "v1.0", method: "GET", body: null,
  };
  const isGroup = action === "sets";
  const verify = isGroup || "setId" in pin.consumes && action !== "set" ? {
    authority: pin.topic + (isGroup ? ".group" : ".set"), path: isGroup ? group : set,
    select: isGroup ? "id,scope,parentSiteId" : "id", expand: isGroup ? undefined : expand,
    scope: "TermStore.Read.All", version: "v1.0", method: "GET", body: null,
  } : undefined;
  return { keys, action, owned, context, verify, beforeAndAfter: true, membership: owned ? groupMembershipProbe(pin.operationId).helpers : undefined,
    local: action !== "languages" && context && { scope: "siteCollection", match: "parentSiteId", select: "scope,parentSiteId" },
    select: action === "group" || action === "groups" ? "parentSiteId" : undefined, expand: action === "set" ? expand : undefined };
}
type Policy = NonNullable<ReturnType<typeof vocabularyPolicy>>;
type Row = Record<string, unknown>;
function check(valid: unknown): asserts valid {
  if (!valid) throw new GraphError("provider_error");
}
function live(row: unknown): asserts row is Row {
  check(object(row) && !Object.hasOwn(row, "@removed") && row.deleted == null && !Object.hasOwn(row, "value") &&
    !Object.hasOwn(row, "@odata.nextLink") && !Object.hasOwn(row, "@odata.deltaLink"));
}
function localGroup(row: unknown, args: Row) {
  live(row);
  check(row.scope === "siteCollection" && row.parentSiteId === args.siteId &&
    (!args.groupId || row.id === args.groupId));
}
export function checkVocabulary(policy: Policy, row: unknown, args: Row) {
  live(row);
  switch (policy.action) {
    case "groups": case "group": localGroup(row, args); break;
    case "set": localGroup(row.parentGroup, args); break;
    case "children": check(row.id !== args.termId); break;
    case "relations": case "termRelations": check(row.relationship === "pin" || row.relationship === "reuse"); break;
  }
}

// Each probe uses the ancestor's own authority. No group-scoped term URL is
// issued. A group site is selected by its documented root and checked again
// against both the composite site ID and the current tenant on every page.
export function vocabularyProbe(policy: Policy, args: Row, tenant?: string) {
  return async (get: (authority: string, url: string) => Promise<Row>) => {
    const base = "https://graph.microsoft.com/v1.0";
    const path = (template: string) => template.replace("{site-id}", encodeURIComponent(String(args.siteId)))
      .replace("{group-id}", String(template === groupRoot ? args.ownerId : args.groupId))
      .replace("{set-id}", String(args.setId));
    const stamps: unknown[] = [];
    if (policy.owned) {
      const probe = groupMembershipProbe(root).probe;
      check(probe);
      stamps.push(await probe({ groupId: args.ownerId }, url => get(owner, url)));
    }
    if (policy.context) {
      const url = new URL(base + path(policy.context.path));
      url.searchParams.set("$select", policy.context.select);
      const row = await get(policy.context.authority, url.href);
      live(row);
      check(row.id === args.siteId);
      checkLibrarySite(row, args.siteId, tenant);
      stamps.push(row.id);
    }
    if (policy.verify) {
      const isGroup = policy.action === "sets";
      const url = new URL(base + path(policy.verify.path));
      url.searchParams.set("$select", policy.verify.select);
      if (policy.verify.expand) url.searchParams.set("$expand", policy.verify.expand);
      const row = await get(policy.verify.authority, url.href);
      live(row);
      check(row.id === (isGroup ? args.groupId : args.setId));
      localGroup(isGroup ? row : row.parentGroup, args);
      stamps.push(row.id);
    }
    return JSON.stringify(stamps);
  };
}
