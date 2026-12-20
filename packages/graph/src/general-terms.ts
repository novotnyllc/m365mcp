import type { ReadSpec } from "./contracts.ts";
import { GraphError, object } from "./mail.ts";

// The beta general store has no site selector. Only a named global group
// can seed this chain. Site and system groups cannot issue references here.
const base = {
  method: "GET", effect: "read", scope: "TermStore.Read.All", revision: "1", version: "beta",
  source: "SharePoint", target: "termStore", topic: "sharepoint.terms", paging: "page",
} as const;
const group = "/termStore/groups/{group-id}";
const set = "/termStore/sets/{set-id}";
const term = set + "/terms/{term-id}";
const groupFields = { id: "guid", displayName: "string", scope: "string" } as const;
const names = [{ languageTag: "string", name: "string" }] as const;
const date = { optional: { nullable: "string" } } as const;
const labels = { id: "guid", labels: [{ name: "string", languageTag: "string", isDefault: "boolean" }],
  lastModifiedDateTime: date } as const;
const detail = { ...labels, createdDateTime: date };
const groups = "sharepoint.terms.groups", sets = "sharepoint.terms.sets", checked = "sharepoint.terms.set";
const terms = "sharepoint.terms.terms", children = "sharepoint.terms.children";
const inGroup = {
  args: { groupId: "guid" }, ids: { "group-id": "groupId" },
  consumes: { groupId: { kind: groups, from: [groups] } },
} as const;
const inGroupSet = {
  args: { groupId: "guid", setId: "guid" },
  consumes: { ...inGroup.consumes, setId: { kind: sets, from: [sets], parents: ["groupId"] } },
} as const;
const inSet = {
  args: { groupId: "guid", setId: "guid" }, ids: { "set-id": "setId" },
  consumes: { ...inGroup.consumes, setId: { kind: checked, from: [checked], parents: ["groupId"] } },
} as const;
const inTerm = {
  args: { ...inSet.args, termId: "guid" }, ids: { "set-id": "setId", "term-id": "termId" },
  consumes: { ...inSet.consumes, termId: { kind: terms, from: [terms, children], parents: ["groupId", "setId"] } },
} as const;
const pins = [
  { ...base, op: "sharepoint.terms.languages", path: "/termStore", operationId: "termStore.store.GetStore",
    documentation: "termstore-store-get", paging: "single", fields: { defaultLanguageTag: "string", languageTags: ["string"] } },
  { ...base, revision: "2", op: groups, path: "/termStore/groups", operationId: "termStore.ListGroups", documentation: "termstore-list-groups",
    args: { name: "text" }, filter: { field: "displayName", op: "eq", arg: "name" }, fields: groupFields,
    produces: { field: "id", kind: groups } },
  { ...base, ...inGroup, revision: "2", op: "sharepoint.terms.group", path: group, operationId: "termStore.GetGroups",
    documentation: "termstore-group-get", paging: "single", fields: groupFields },
  { ...base, ...inGroup, op: sets, path: group + "/sets", operationId: "termStore.groups.ListSets",
    documentation: "termstore-group-list-sets", fields: { id: "guid", localizedNames: names },
    produces: { field: "id", kind: sets } },
  { ...base, ...inGroupSet, revision: "2", op: checked, path: set, operationId: "termStore.GetSets", documentation: "termstore-set-get",
    paging: "single", termSet: true, ids: inSet.ids, matchArgs: { "parentGroup.id": "groupId" },
    fields: { id: "guid", localizedNames: names, createdDateTime: date }, produces: { field: "id", kind: checked } },
  { ...base, ...inSet, op: terms, path: set + "/children", operationId: "termStore.sets.ListChildren",
    documentation: "termstore-term-list-children", fields: labels, produces: { field: "id", kind: terms } },
  { ...base, ...inTerm, op: children, path: term + "/children", operationId: "termStore.sets.terms.ListChildren",
    documentation: "termstore-term-list-children", fields: labels, produces: { field: "id", kind: terms } },
  { ...base, ...inTerm, op: "sharepoint.terms.term", path: term, operationId: "termStore.sets.GetTerms",
    documentation: "termstore-term-get", paging: "single", fields: detail },
  { ...base, ...inTerm, op: "sharepoint.terms.groupTerm", path: group + "/sets/{set-id}/terms/{term-id}",
    ids: { ...inGroup.ids, ...inTerm.ids }, operationId: "termStore.groups.sets.GetTerms",
    documentation: "termstore-term-get", paging: "single", fields: detail },
  { ...base, ...inSet, op: "sharepoint.terms.relations", path: set + "/relations", operationId: "termStore.sets.ListRelations",
    documentation: "termstore-term-list-relations", fields: { relationship: "string" } },
  { ...base, ...inTerm, op: "sharepoint.terms.termRelations", path: term + "/relations",
    operationId: "termStore.sets.terms.ListRelations", documentation: "termstore-term-list-relations",
    fields: { relationship: "string" } },
] as const;

export function generalTermSpecs() { return structuredClone(pins); }

export function generalTermPolicy(spec: ReadSpec) {
  const reserved = (kind?: string) => kind?.startsWith("sharepoint.terms.");
  if (!reserved(spec.op) && !/^\/termStore(?:\/|$)/i.test(spec.path) && !reserved(spec.produces?.kind) &&
      !Object.values(spec.consumes ?? {}).some(c => reserved(c.kind))) return;
  const pin = pins.find(p => p.op === spec.op);
  const { label: _label, description: _description, example: _example, terms: _terms, ...wire } = spec;
  if (!pin || Object.keys(wire).length !== Object.keys(pin).length ||
      !Object.entries(pin).every(([key, value]) => JSON.stringify(Reflect.get(wire, key)) === JSON.stringify(value))) {
    throw new Error("Invalid general term store contract");
  }
}

// The pinned group-get example returns scope=global even for a group
// carrying a site ID. Require explicit null on every checked general group.
// Evidence is selected privately and never becomes a public result field.
export function generalGroupEvidence(op: string) {
  if (op === groups || op === "sharepoint.terms.group") return { select: "parentSiteId", parentSiteId: null };
  if (op === checked) return { expand: "parentGroup($select=id,scope,parentSiteId)", parentSiteId: null };
}

export function checkGeneralTerm(op: string, row: unknown, args: Record<string, unknown>) {
  if (!object(row)) throw new GraphError("provider_error");
  if (op === groups || op === "sharepoint.terms.group" || op === checked) {
    const parent = op === checked ? row.parentGroup : row;
    if (!object(parent) || parent.scope !== "global" || parent.parentSiteId !== null) throw new GraphError("provider_error");
  }
  if (op === children && row.id === args.termId) throw new GraphError("provider_error");
  if (op.endsWith("Relations") || op.endsWith(".relations")) {
    if (row.relationship !== "pin" && row.relationship !== "reuse") throw new GraphError("provider_error");
  }
}
