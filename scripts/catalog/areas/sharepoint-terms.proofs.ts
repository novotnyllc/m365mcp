import assert from "node:assert/strict";
import { pendingSiteReads, reads } from "../../../packages/graph/src/reads/sharepoint.ts";
import type { Evidence } from "../families.ts";
import type { Resolution } from "../resolution.ts";

const prefix = "/sites/{site-id}/termStore";
const suffix = "/sets/{set-id}/terms/{term-id}";
const operations = [
  ["sharepoint.taxonomy.term", "sites.termStore.sets.GetTerms", prefix + suffix],
  ["sharepoint.taxonomy.groupTerm", "sites.termStore.groups.sets.GetTerms", prefix + "/groups/{group-id}" + suffix],
] as const;
const scope = "TermStore.Read.All";
const documentation = "termstore-term-get";
const term = "microsoft.graph.termStore.term";

// Both routes are documented. They differ in their path arguments and
// authority, so each has its own primary selection, never a navigation alias.
export const termSelections: readonly Resolution[] = operations.flatMap(([op, operationId, path]) => {
  const t = [...reads, ...pendingSiteReads].find(r => r.transport.id === op)?.transport;
  assert(t && t.authority === op && t.operationId === operationId && t.path === path && t.scope === scope &&
    t.version === "v1.0" && t.method === "GET" && t.effect === "read" && t.target === "sites" &&
    t.paging === "single" && t.documentation === documentation, "unexpected term lookup");
  const reason = op === "sharepoint.taxonomy.term" ?
    "Check one term from the verified set and site. Return only its reference, labels and dates." :
    "Require the group's original set and a term issued for the same verified site and set. Keep the group in the URL.";
  const selected = { ...t, kind: "selected" as const, sourceId: "v1.0:" + operationId, transportId: op, reason };
  return [selected, { ...selected, kind: "alternate" as const, sourceId: "beta:" + operationId, version: "beta" as const,
    reason: reason + " Both versions document this exact single-term path, permission and projection." }];
});

export function assertTermRoutes(input: Evidence) {
  const sources = new Map(input.sources.map(row => [row.id, row]));
  for (const version of ["v1.0", "beta"]) {
    const page = version + ":api/" + documentation + ".md";
    const [direct, grouped] = operations.map(([, op]) => sources.get(version + ":" + op));
    if (!direct && !grouped) continue;
    assert(direct?.kind === "operation" && grouped?.kind === "operation" && direct.grouped.includes(grouped.path) &&
      grouped.grouped.includes(direct.path), "missing reciprocal site term routes");
    const schema = input.groupSchemas?.get(direct.id);
    assert(schema && schema === input.groupSchemas?.get(grouped.id), "different term response declarations");
    for (const [, op, path] of operations) {
      const row = sources.get(version + ":" + op);
      assert(row?.kind === "operation" && row.topic === "SharePoint" && row.version === version &&
        row.operationId === op && row.selector === "sites" && row.path === path && row.method === "GET" && !row.body &&
        row.documentation.includes(documentation) && row.scopes.includes(scope) && !input.unsupported?.has(page) &&
        (input.pageScopes.get(page + "#" + row.id) ?? input.pageScopes.get(page))?.includes(scope) &&
        input.apiRequests?.get(page)?.has("GET " + path.replace(/\{[\w-]+\}/g, "{}")), "unverified site term path " + op);
      assert.deepEqual(row.parameters, [...path.matchAll(/\{([\w-]+)\}/g)].map(m => m[1]).concat("$select", "$expand"),
        "unexpected site term parameters");
      const model = input.models?.get(row.id);
      assert(model?.response === term && model.target === term && model.parent === "microsoft.graph.termStore.set" &&
        !model.request && !model.collection, "unexpected site term model");
    }
  }
}
