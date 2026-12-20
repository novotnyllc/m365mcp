import type { ReadSpec } from "./contracts.ts";
import { GraphError, object } from "./mail.ts";

// The existing children read remains a label summary. Only this separate
// permission can issue references for terms below the first level.
export const branch = "sharepoint.taxonomy.branch";
const terms = "sharepoint.taxonomy.terms";
const set = "sharepoint.taxonomy.set";
const term = "/sites/{site-id}/termStore/sets/{set-id}/terms/{term-id}";
const parents = {
  siteId: { kind: "sharepoint.site", from: ["sharepoint.sites.followed", "sharepoint.sites.root", "sharepoint.sites.get"] },
  setId: { kind: set, from: [set], parents: ["siteId"] },
} as const;
const termId = { kind: terms, from: [branch], parents: ["siteId", "setId"] } as const;
const date = { optional: { nullable: "string" } } as const;
const labels = { id: "guid", labels: [{ name: "string", languageTag: "string", isDefault: "boolean" }],
  lastModifiedDateTime: date } as const;
const base = {
  method: "GET", effect: "read", scope: "TermStore.Read.All", revision: "1", version: "v1.0",
  source: "SharePoint", target: "sites", topic: "sharepoint.taxonomy", paging: "page",
  ids: { "site-id": "siteId", "set-id": "setId", "term-id": "termId" },
  args: { siteId: "siteId", setId: "guid", termId: "guid" }, consumes: { ...parents, termId },
} as const;
const pins = [
  { ...base, op: branch, path: term + "/children", operationId: "sites.termStore.sets.terms.ListChildren",
    documentation: "termstore-term-list-children", consumes: { ...parents, termId: { ...termId, from: [terms, branch] } },
    fields: labels, produces: { field: "id", kind: terms } },
  { ...base, op: "sharepoint.taxonomy.descendant", path: term, operationId: "sites.termStore.sets.GetTerms",
    documentation: "termstore-term-get", paging: "single", fields: { ...labels, createdDateTime: date } },
  { ...base, op: "sharepoint.taxonomy.branchRelations", path: term + "/relations",
    operationId: "sites.termStore.sets.terms.ListRelations", documentation: "termstore-term-list-relations",
    fields: { relationship: "string" } },
] as const;
export function siteBranchSpecs() { return structuredClone(pins); }

export function siteBranchPolicy(spec: ReadSpec) {
  const pin = pins.find(t => t.op === spec.op);
  if (!pin && !Object.values(spec.consumes ?? {}).some(c => c.from.includes(branch))) return;
  const { label: _label, description: _description, example: _example, terms: _terms, ...wire } = spec;
  if (!pin || Object.keys(wire).length !== Object.keys(pin).length ||
      !Object.entries(pin).every(([key, value]) => JSON.stringify(Reflect.get(wire, key)) === JSON.stringify(value))) {
    throw new Error("Invalid site term navigation");
  }
}

export function checkSiteBranch(op: string, row: unknown, termId: unknown) {
  if (op === branch && (!object(row) || row.id === termId)) throw new GraphError("provider_error");
  if (op === "sharepoint.taxonomy.branchRelations" &&
      (!object(row) || row.relationship !== "pin" && row.relationship !== "reuse")) throw new GraphError("provider_error");
}
