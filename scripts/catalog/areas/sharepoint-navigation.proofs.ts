import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { heldPagePlacements, heldSiteNavigation } from "../../../packages/graph/src/reads/site-navigation.ts";
import type { Evidence } from "../families.ts";
import type { Resolution, SiblingProof, Transport } from "../resolution.ts";

// Pin the complete contracts including each reference chain, position query,
// paging, field expansion and private response checks. No beta sibling grants.
const transports = heldSiteNavigation.map(r => r.transport);
assert.equal(createHash("sha256").update(JSON.stringify(transports)).digest("hex"),
  "ef328d1bb5625b3a9153dfe3a5159d7f4c929e8cb18c16045a1a1138c2bde311", "review SharePoint navigation contracts");

export const siteNavigationPairs = new Map([
  ["v1.0:sites.ListOperations", ["sharepoint.sites.progress", "sharepoint.sites.operations"]],
  ["v1.0:sites.lists.ListOperations", ["sharepoint.lists.progress", "sharepoint.lists.operations"]],
  ["v1.0:sites.GetColumns", ["sharepoint.columns.siteColumn", "sharepoint.columns.siteFormat"]],
  ["v1.0:sites.lists.GetColumns", ["sharepoint.columns.listColumn", "sharepoint.columns.listFormat"]],
  ["v1.0:sites.lists.ListItems", ["sharepoint.items.list", "sharepoint.items.titles"]],
  ["v1.0:sites.lists.items.GetVersions", ["sharepoint.versions.get", "sharepoint.versions.title"]],
]);

export function siteNavigationPair(primary: Exclude<Resolution, { kind: "excluded" }>, second: SiblingProof, t?: Transport) {
  const pair = siteNavigationPairs.get(primary.sourceId);
  assert(pair && t && primary.kind === "selected" && second.kind === primary.kind && second.sourceId === primary.sourceId &&
    primary.transportId === pair[0] && primary.authority === primary.transportId && second.transportId === pair[1] &&
    t.id === second.authority && second.authority === second.transportId, "different site navigation authority");
  assert.deepEqual(t, transports.find(row => row.id === t.id), "different site navigation transport");
  for (const key of ["scope", "method", "version", "target", "effect", "documentation", "path", "paging"] as const) {
    assert(primary[key] === t[key] && second[key] === t[key], "different site navigation " + key);
  }
  assert(t.preconditions === second.preconditions && t.projection === second.projection, "different site navigation evidence");
}

export function withSiteNavigation(primary: Resolution): Resolution {
  const pair = siteNavigationPairs.get(primary.sourceId);
  if (!pair) return primary;
  assert(primary.kind === "selected" && primary.transportId === pair[0] && !primary.siblings);
  const t = transports.find(t => t.id === pair[1]);
  assert(t && primary.sourceId === t.version + ":" + t.operationId);
  const reason = t.id.endsWith(".operations") ? "Issue operation references only for this verified site or list." :
    t.id.endsWith("Format") ? "Read number, currency and date settings for a checked column without defaults or formulas." :
      "Read only the Title field and change time for this list page or this exact version. Separate consent is required.";
  return { ...primary, siblings: [{ ...t, kind: "selected", sourceId: primary.sourceId, transportId: t.id, reason }] };
}

export const siteNavigationSelections: Resolution[] = [];
for (const t of transports) {
  const sourceId = t.version + ":" + t.operationId;
  if (siteNavigationPairs.has(sourceId)) continue;
  if (t.documentation === "sitepage-getwebpartsbyposition") {
    const path = t.path.replace(/\{[\w-]+\}/g, "{}");
    assert.equal(t.operationId, t.version + ":api/" + t.documentation + ".md#GET " + path);
    siteNavigationSelections.push({ ...t, path, sourceId: t.operationId, transportId: t.id, kind: "omission",
      reason: t.version === "beta" ? "Use the verified page’s numeric section and column to identify parts without HTML." :
        "Use the fixed vertical section selector on the selected page. Return kinds and standard part display metadata only." });
    continue;
  }
  assert.equal(t.documentation, "richlongrunningoperation-get");
  const detail = { ...t, sourceId, transportId: t.id, kind: "selected" as const,
    reason: "Match one operation ID and every parent from the selected site or list. Omit errors, resource URLs and actors." };
  siteNavigationSelections.push(detail, { ...detail, kind: "alternate", version: "beta", sourceId: "beta:" + t.operationId,
    reason: detail.reason + " The beta item path, response model, delegated scope and single-object controls agree." });
}

const common = ["top", "skip", "search", "filter", "count"].map(name => "#/components/parameters/" + name);
export function assertSiteNavigation(input: Evidence) {
  const sources = new Map(input.sources.map(row => [row.id, row]));
  for (const t of transports) {
    const omission = t.operationId.startsWith(t.version + ":api/");
    for (const version of t.documentation === "richlongrunningoperation-get" ? ["v1.0", "beta"] : [t.version]) {
      const id = omission ? t.operationId : version + ":" + t.operationId;
      const row = sources.get(id);
      if (!row) continue;
      const page = version + ":api/" + t.documentation + ".md";
      const path = t.path.replace(/\{[\w-]+\}/g, "{}");
      assert(row.topic === "SharePoint" && row.version === version && row.method === "GET" &&
        row.path === (omission ? path : t.path) && row.scopes.includes("Sites.Read.All") &&
        !input.unsupported?.has(page) && (input.pageScopes.get(page + "#" + id) ?? input.pageScopes.get(page))?.includes(t.scope) &&
        input.apiRequests?.get(page)?.has("GET " + path), "unverified site navigation " + id);
      if (omission) {
        assert(row.kind === "documentation" && row.documentation === t.documentation && row.request === "GET " + path);
        continue;
      }
      assert(row.kind === "operation" && row.selector === "sites" && row.operationId === t.operationId &&
        row.documentation.includes(t.documentation) && !row.body);
      const many = t.paging === "page";
      assert.deepEqual(row.parameters, [...t.path.matchAll(/\{([\w-]+)\}/g)].map(m => m[1])
        .concat(many ? [...common, "$orderby"] : [], "$select", "$expand"), "unexpected site navigation parameters");
      const graph = "microsoft.graph.";
      const parent = graph + (t.path.includes("/items/") ? "listItem" : t.path.includes("/lists/") ? "list" : "site");
      const type = graph + (t.path.includes("/operations") ? "richLongRunningOperation" : t.path.includes("/columns") ?
        "columnDefinition" : t.path.includes("/versions/") ? "listItemVersion" : "listItem");
      const response = type + (many ? "CollectionResponse" : "");
      const model = input.models?.get(id);
      assert(model && !model.request && model.parent === parent && model.target === response &&
        model.response === response && model.collection === (many ? type : undefined), "unexpected site navigation model " + id);
    }
  }
}

// webpart-get and webpart-getposition both distinguish {webpart-id} at the
// page root from {webpart-index} in a column or sidebar ({webPartIndex} in
// beta). The latter is an order within that container, never an object ID.
const placed = heldPagePlacements.map(r => r.transport);
assert.equal(createHash("sha256").update(JSON.stringify(placed)).digest("hex"),
  "30b06ba414d4ed8eb196223fbb4d9037e6b960c0616e18a2166a2e4b2004275f", "review indexed web part contracts");
for (const t of placed) {
  const path = t.path.replace(/\{[\w-]+\}/g, "{}");
  assert.equal(t.operationId, "v1.0:api/" + t.documentation + ".md#GET " + path);
  const reason = t.documentation === "webpart-get" ?
    "Check the indexed occupant against the selected web part in this exact container before sealing its index and identity." :
    "Check every coordinate and reverify the selected web part at that index before and after reading the position.";
  const selected = { ...t, path, sourceId: t.operationId, transportId: t.id, kind: "omission" as const, reason };
  siteNavigationSelections.push(selected, { ...selected, kind: "alternate", version: "beta",
    sourceId: t.operationId.replace(/^v1\.0:/, "beta:"), reason: reason +
      " The beta template has the same indexed selector, scope, single response and verified display fields." });
}

export function placementHelper(t: Transport, registry: ReadonlyMap<string, Transport>) {
  const pin = placed.find(p => p.id === t.id);
  if (!pin) return;
  assert.deepEqual(t, pin, "different placement guard");
  const { placement, consumes } = JSON.parse(t.preconditions);
  if (!placement.verifyBeforeAndAfter) return;
  const issuer = registry.get(placement.verifyBeforeAndAfter);
  assert(issuer && issuer.path + "/getPositionOfWebPart" === t.path && issuer.scope === t.scope &&
    issuer.documentation === "webpart-get" && consumes.partId.kind === issuer.id, "missing indexed web part check");
  assert.deepEqual(issuer, placed.find(p => p.id === issuer.id), "different placement issuer");
  return issuer.operationId;
}

export function assertPlacements(input: Evidence) {
  const sources = new Map(input.sources.map(row => [row.id, row]));
  for (const t of placed) {
    for (const version of ["v1.0", "beta"]) {
      const id = t.operationId.replace(/^v1\.0:/, version + ":");
      const row = sources.get(id);
      if (!row) continue;
      const page = version + ":api/" + t.documentation + ".md";
      const path = t.path.replace(/\{[\w-]+\}/g, "{}");
      const position = input.resourcePages?.get(version + ":resources/webpartposition.md");
      const part = input.resourcePages?.get(version + ":resources/webpart.md");
      assert(row.topic === "SharePoint" && row.kind === "documentation" && row.documentation === t.documentation &&
        row.method === "GET" && row.version === version && row.path === path && row.request === "GET " + path &&
        row.scopes.includes(t.scope) && input.pageScopes.get(page)?.includes(t.scope) && !input.unsupported?.has(page) &&
        input.apiRequests?.get(page)?.has(row.request) && part?.includes("../api/webpart-get.md") &&
        position?.includes("webPartIndex") && position.includes("order of the web part in this column or section") &&
        ["columnId", "horizontalSectionId", "isInVerticalSection"].every(key => position.includes(key)),
      "unverified indexed web part placement " + id);
    }
  }
}
