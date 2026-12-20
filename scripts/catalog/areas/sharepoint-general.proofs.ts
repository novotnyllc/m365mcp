import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { generalTermReads } from "../../../packages/graph/src/reads/general-terms.ts";
import type { Evidence } from "../families.ts";
import type { Resolution } from "../resolution.ts";

// Pin all projections, selectors, reference issuers, matching, paging, and
// the named group filter. The beta store never aliases a site or an M365 group.
const transports = generalTermReads.map(r => r.transport);
assert.equal(createHash("sha256").update(JSON.stringify(transports)).digest("hex"),
  "441e44639344b0beb8562404de6a7881712cbb2eb993a10a541ba433d17c1010", "review general term store contracts");
const scope = "TermStore.Read.All";
const reasons: Record<string, string> = {
  languages: "Read the general store's language tags, without enumerating groups or terms.",
  groups: "Match one exact group display name. Check global scope and reject site or system groups before issuing references.",
  group: "Read the selected global group by sealed ID and check its scope again.",
  sets: "Read a bounded page of localized set names in the named global group.",
  set: "Expand parentGroup and require the original group ID and global scope before issuing a checked set.",
  terms: "Read first-level term labels in the checked set and seal the global group and set as parents.",
  children: "Read immediate children only. Keep both global group and set on each term, including deeper levels.",
  term: "Read one term's labels and dates under its verified group and set.",
  groupTerm: "Read the group-qualified term by all three selectors under a separate right.",
  relations: "Return pin and reuse types directly under the set without following relation endpoints.",
  termRelations: "Return pin and reuse types for one selected term without following relation endpoints.",
};

export const generalTermSelections: Resolution[] = transports.map(t => {
  const reason = reasons[t.id.slice("sharepoint.terms.".length)];
  assert(reason && t.id === t.authority && t.target === "termStore" && t.method === "GET" && t.version === "beta" &&
    t.scope === scope && t.effect === "read");
  return { ...t, sourceId: "beta:" + t.operationId, kind: "selected", transportId: t.id, reason };
});

const graph = "microsoft.graph.termStore.";
const common = ["top", "skip", "search", "filter", "count"].map(name => "#/components/parameters/" + name);
const types: Record<string, string> = {
  languages: "store", groups: "group", group: "group", sets: "set", set: "set", terms: "term",
  children: "term", term: "term", groupTerm: "term", relations: "relation", termRelations: "relation",
};

export function assertGeneralTermRoutes(input: Evidence) {
  const source = new Map(input.sources.map(row => [row.id, row]));
  for (const t of transports) {
    const id = "beta:" + t.operationId;
    const row = source.get(id);
    if (!row) continue;
    const key = t.id.slice("sharepoint.terms.".length);
    const page = "beta:api/" + t.documentation + ".md";
    assert(row.kind === "operation" && row.method === "GET" && row.path === t.path && row.version === "beta" &&
      row.selector === "termStore" && row.topic === "SharePoint" && !row.body && row.operationId === t.operationId &&
      row.documentation.includes(t.documentation) && row.scopes.includes(scope) && !input.unsupported?.has(page) &&
      (input.pageScopes.get(page + "#" + id) ?? input.pageScopes.get(page))?.includes(scope) &&
      input.apiRequests?.get(page)?.has("GET " + t.path.replace(/\{[\w-]+\}/g, "{}")), "unproven general term selector " + id);
    const many = t.paging === "page";
    assert.deepEqual(row.parameters, [...t.path.matchAll(/\{([\w-]+)\}/g)].map(m => m[1])
      .concat(many ? [...common, "$orderby"] : [], "$select", "$expand"), "unexpected term store parameters");
    const model = input.models?.get(id);
    const type = graph + types[key];
    const parent = key === "languages" ? undefined : graph + (key === "sets" ? "group" :
      ["group", "groups", "set"].includes(key) ? "store" : ["children", "termRelations"].includes(key) ? "term" : "set");
    const response = type + (many ? "CollectionResponse" : "");
    assert(model && !model.request && model.parent === parent && model.target === response && model.response === response &&
      model.collection === (many ? type : undefined), "unexpected term store model " + id);
    if (types[key] === "group" || key === "set") {
      const group = input.resourcePages?.get("beta:resources/termstore-group.md");
      assert(group?.includes("parentSiteId") && group.includes("ID of the parent site of this group."), "missing group site evidence");
      const p = JSON.parse(t.preconditions);
      assert.deepEqual(p.groupEvidence, key === "set"
        ? { expand: "parentGroup($select=id,scope,parentSiteId)", parentSiteId: null }
        : { select: "parentSiteId", parentSiteId: null });
      assert(!t.projection.includes("parentSiteId") && !t.projection.includes("parentGroup"));
    }
    const resource = input.resourcePages?.get("beta:resources/termstore-" + types[key] + ".md");
    assert(resource?.includes("Namespace: microsoft.graph.termStore") &&
      (types[key] !== "group" || resource.includes("`global`, `system`, and `siteCollection`")) &&
      (types[key] !== "set" || resource.includes("parent [group] that contains the set")) &&
      (types[key] !== "relation" || resource.includes("`pin`, `reuse`")), "different term store definition " + id);
  }
}
