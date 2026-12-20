import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { heldVocabularies } from "../../../packages/graph/src/reads/site-vocabulary.ts";
import type { Evidence } from "../families.ts";
import type { Resolution, SiblingProof, Transport } from "../resolution.ts";

// Scope applies to the exact documented wire request. No selector under
// /groups/{group-id}/sites/{site-id}/termStore receives this evidence.
const [root, ...terms] = heldVocabularies.map(r => r.transport);
assert(root && root.id === "sharepoint.groupSite.root");
assert.equal(createHash("sha256").update(JSON.stringify([root, ...terms])).digest("hex"),
  "4408e31bcdcd9febbcde141d170c4e44c89c3d3ff7893155b14e284c7056415b", "review local vocabulary bindings");
const path = "/groups/{}/sites/root";
const teamSite = { ...root, sourceId: root.operationId, path, kind: "omission" as const, transportId: root.id,
  reason: "Check direct Unified membership before and after selecting this group’s root site. Verify the tenant, collection and web." };
export const groupSiteSelections: readonly Resolution[] = [teamSite, { ...teamSite, version: "beta", kind: "alternate",
  sourceId: root.operationId.replace(/^v1\.0:/, "beta:"), reason: teamSite.reason + " Both site-get references use this exact root selector." }];

export const vocabularySources = new Set(terms.map(t => "v1.0:" + t.operationId));
function siblings(id: string) {
  return terms.filter(t => "v1.0:" + t.operationId === id);
}
export function withVocabularies(primary: Resolution): Resolution {
  if (!vocabularySources.has(primary.sourceId)) return primary;
  assert(primary.kind === "selected" && primary.authority.startsWith("sharepoint.taxonomy."));
  const extra = siblings(primary.sourceId).map(t => ({
    ...t, kind: "selected" as const, sourceId: primary.sourceId, transportId: t.id,
    reason: (t.id.startsWith("sharepoint.groupSite.") ?
      "Recheck the signed-in user’s direct membership and this group’s exact root site." : "Recheck the individually selected site.") +
      (t.id.endsWith(".languages") ? " Only return the default term store language." :
        " Require siteCollection scope and its matching parentSiteId. Never follow a relation endpoint."),
  }));
  assert.equal(extra.length, 2);
  return { ...primary, siblings: [...primary.siblings ?? [], ...extra] };
}
export function vocabularyPair(primary: Exclude<Resolution, { kind: "excluded" }>, second: SiblingProof, t?: Transport) {
  const canonical = siblings(primary.sourceId).find(p => p.id === second.transportId);
  if (!canonical) return false;
  assert(t && primary.kind === "selected" && second.kind === primary.kind && primary.authority.startsWith("sharepoint.taxonomy.") &&
    second.authority === canonical.id && second.sourceId === primary.sourceId && primary.scope === t.scope &&
    primary.path === t.path && primary.documentation === t.documentation && primary.paging === t.paging);
  assert.deepEqual(t, canonical, "changed site vocabulary binding");
  return true;
}

export function vocabularyChecks(t: Transport, registry: ReadonlyMap<string, Transport>) {
  const pin = [root, ...terms].find(p => p?.id === t.id);
  if (!pin) return;
  assert.deepEqual(t, pin);
  const v = JSON.parse(t.preconditions).vocabulary;
  const helpers = [...v.membership ?? [], v.context, v.verify].filter(Boolean);
  const sources = helpers.map(probe => {
    const parent = registry.get(probe.authority);
    assert(parent && parent.method === probe.method && parent.scope === probe.scope && parent.effect === "read" &&
      parent.version === probe.version && parent.path === probe.path && probe.body === null, "incorrect vocabulary probe");
    return parent.operationId.startsWith("v1.0:") ? parent.operationId : parent.version + ":" + parent.operationId;
  });
  // The root is an independent request. A sibling keeps its own preconditions
  // without adding a membership requirement to the original site read.
  if (t.id === teamSite.transportId) return sources;
}

export function assertVocabularies(input: Evidence) {
  const rows = new Map(input.sources.map(row => [row.id, row]));
  for (const selected of groupSiteSelections) {
    const row = rows.get(selected.sourceId);
    if (!row) continue;
    const page = row.version + ":api/site-get.md";
    const site = input.resourcePages?.get(row.version + ":resources/site.md");
    const ids = input.resourcePages?.get(row.version + ":resources/sharepointids.md");
    assert(row.kind === "documentation" && row.topic === "SharePoint" && row.documentation === "site-get" &&
      row.path === path && row.method === "GET" && row.request === "GET " + path &&
      input.apiRequests?.get(page)?.has(row.request) && row.scopes.includes("Sites.Read.All") &&
      input.pageScopes.get(page)?.includes("Sites.Read.All") && !input.unsupported?.has(page) &&
      site?.includes("/groups/{group-id}/sites/root") && site.includes("sharepointIds") &&
      ["tenantId", "siteId", "webId"].every(key => ids?.includes(key)), "unverified group site selector");
  }
  if (!rows.has("v1.0:sites.termStore.ListGroups")) return;
  const group = input.resourcePages?.get("v1.0:resources/termstore-group.md");
  const set = input.resourcePages?.get("v1.0:resources/termstore-set.md");
  assert(group?.includes("parentSiteId") && group.includes("ID of the parent site of this group.") &&
    group.includes("`global`, `system`, and `siteCollection`") && set?.includes("parentGroup") &&
    set.includes("parent [group] that contains the set"), "missing local term ownership evidence");
  for (const id of vocabularySources) {
    const row = rows.get(id);
    const t = siblings(id)[0]!;
    const doc = "v1.0:api/" + t.documentation + ".md";
    const route = "GET " + t.path.replace(/\{[\w-]+\}/g, "{}");
    assert(row?.kind === "operation" && row.operationId === t.operationId && row.version === t.version && row.path === t.path &&
      row.topic === "SharePoint" && row.selector === "sites" && !row.body && row.method === "GET" &&
      row.documentation.includes(t.documentation) && row.scopes.includes(t.scope) && !input.unsupported?.has(doc) &&
      (input.pageScopes.get(doc + "#" + id) ?? input.pageScopes.get(doc))?.includes(t.scope) &&
      input.apiRequests?.get(doc)?.has(route), "unproven selected site term request " + id);
    const many = t.paging === "page";
    const options = ["top", "skip", "search", "filter", "count"].map(name => "#/components/parameters/" + name);
    assert.deepEqual(row.parameters, [...t.path.matchAll(/\{([\w-]+)\}/g)].map(m => m[1])
      .concat(many ? [...options, "$orderby"] : [], "$select", "$expand"), "unexpected site taxonomy parameters");
    const model = input.models?.get(id);
    const graph = "microsoft.graph.termStore.";
    const name = t.documentation;
    const type = name === "termstore-store-get" ? "store" : name.includes("relations") ? "relation" : name.includes("-term-") ? "term" :
      name === "termstore-group-list-sets" || name === "termstore-set-get" ? "set" : "group";
    const parent = t.path.includes("/terms/{term-id}/") ? "term" : type === "relation" || type === "term" ? "set" :
      name === "termstore-group-list-sets" ? "group" : "store";
    const response = graph + type + (many ? "CollectionResponse" : "");
    assert(model && model.response === response && model.target === response && model.parent === (type === "store" ? "microsoft.graph.site" : graph + parent) &&
      !model.request && model.collection === (many ? graph + type : undefined), "unverified site taxonomy model " + id);
  }
}
