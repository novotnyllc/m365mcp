import assert from "node:assert/strict";
import test from "node:test";
import { evidenceReads, extraReads } from "../../packages/graph/src/registry.ts";
import { generalTermReads } from "../../packages/graph/src/reads/general-terms.ts";
import { generalTermSelections, assertGeneralTermRoutes } from "./areas/sharepoint-general.proofs.ts";
import { resolutions } from "./areas/sharepoint.ts";
import { siteBranchPair, siteBranches } from "./resolution-site-branches.ts";
import { termChain, termTask } from "./term-navigation.ts";
import { trustedReads, type Transport } from "./resolution.ts";
import type { Source } from "./families.ts";

const registry = new Map<string, Transport>(trustedReads(evidenceReads).map(t => [t.id, t]));
const site = "/sites/{site-id}/termStore";
const path = site + "/groups/{group-id}/sets/{set-id}/children";
const canonical = site + "/sets/{set-id}/children";
const key = (type: string) => ({ in: "path", required: true, name: type + "-id", "x-ms-docs-key-type": type });
const get = { operationId: "sites.termStore.sets.ListChildren", responses: { "2XX": { schema: "terms" } } };
const routes = {
  [path]: { get: { ...get, operationId: "sites.termStore.groups.sets.ListChildren" }, parameters: [key("site"), key("group"), key("set")],
    "x-ms-docs-grouped-path": [canonical] },
  [canonical]: { get, parameters: [key("site"), key("set")], "x-ms-docs-grouped-path": [path] },
};

test("only selected term actions can witness a task and their original scope and parent checks are required", () => {
  const proof = termTask("v1.0", path, routes, registry);
  assert.ok("task" in proof);
  assert.equal(proof.task, "sharepoint.taxonomy.terms");
  assert.deepEqual(proof.rights?.map(t => t.id), ["groups", "sets", "set", "terms"].map(s => "sharepoint.taxonomy." + s));
  assert.equal(proof.steps[0]?.reciprocal, true);
  const set = registry.get("sharepoint.taxonomy.set")!;
  for (const patch of [{ scope: "Sites.Read.All" }, { authority: "sharepoint.terms.set" },
    { target: "termStore" }, { preconditions: JSON.stringify({ ...JSON.parse(set.preconditions), expandParent: undefined }) }]) {
    const changed = new Map(registry).set(set.id, { ...set, ...patch });
    assert.throws(() => termTask("v1.0", path, routes, changed));
  }
  const missing = { ...routes, [canonical]: { ...routes[canonical]!, "x-ms-docs-grouped-path": [] } };
  assert.ok("blocked" in termTask("v1.0", path, missing, registry));
  for (const patch of [{ "x-ms-pageable": true }, { security: ["other"] }, { deprecated: true }, { responses: { "2XX": "different" } }]) {
    assert.ok(termChain("v1.0", path, { ...routes, [canonical]: { ...routes[canonical]!, get: { ...get, ...patch } } }).blocked);
  }
  for (const alternate of [path + "/$count", "/groups/{group-id}" + path, path.replace("termStore", "termStores/{store-id}"),
    canonical + "/{term-id}/set", canonical + "/{term-id}/relations/{relation-id}/toTerm"]) {
    assert.ok("blocked" in termTask("v1.0", alternate, {}, registry));
  }
  assert.ok("blocked" in termTask("beta", path, routes, registry));
});

test("general taxonomy requires an independent beta page, model and permission per selector", () => {
  assert.equal(generalTermReads.length, 11);
  for (const read of generalTermReads) {
    assert.ok(extraReads.includes(read));
    const t = read.transport;
    assert.ok(generalTermSelections.some(s => s.kind === "selected" && s.transportId === t.id &&
      s.sourceId === "beta:" + t.operationId && s.scope === "TermStore.Read.All" && s.preconditions === t.preconditions));
    for (const ids of read.right.requiresAny ?? []) assert.ok(ids.every(id => id.startsWith("sharepoint.terms.")));
  }
  const t = registry.get("sharepoint.terms.set")!;
  const page = "beta:api/termstore-set-get.md";
  const type = "microsoft.graph.termStore.set";
  const row: Source = {
    kind: "operation", id: "beta:" + t.operationId, operationId: t.operationId, method: "GET", version: "beta",
    topic: "SharePoint", subgroup: "termStore", documentation: [t.documentation], path: t.path, selector: "termStore",
    parameters: ["set-id", "$select", "$expand"], scopes: [t.scope], body: false, grouped: [], unusual: false,
  };
  const input = { sources: [row], pageScopes: new Map([[page, [t.scope]]]),
    resourcePages: new Map([["beta:resources/termstore-group.md", "parentSiteId | ID of the parent site of this group."],
      ["beta:resources/termstore-set.md", "Namespace: microsoft.graph.termStore\nparent [group] that contains the set"]]),
    apiRequests: new Map([[page, new Set(["GET /termStore/sets/{}"])]]),
    models: new Map([[row.id, { parent: "microsoft.graph.termStore.store", response: type, target: type }]]) };
  assertGeneralTermRoutes(input);
  for (const patch of [{ scopes: [] }, { body: true }, { selector: "sites" }, { documentation: [] }, { parameters: ["set-id"] }]) {
    assert.throws(() => assertGeneralTermRoutes({ ...input, sources: [{ ...row, ...patch }] }));
  }
  for (const k of ["pageScopes", "models", "resourcePages", "apiRequests"]) {
    assert.throws(() => assertGeneralTermRoutes({ ...input, [k]: new Map() }));
  }
});

test("site descendant rights preserve approved wire fields and original summary authorities", () => {
  assert.equal(siteBranches.size, 3);
  for (const source of siteBranches.keys()) {
    const primary = resolutions.find(r => r.sourceId === source);
    assert.ok(primary?.kind === "selected");
    const sibling = primary.siblings?.[0];
    assert.ok(sibling && primary.siblings?.length === 3);
    const action = primary.transportId.split(".").at(-1);
    assert.deepEqual(primary.siblings.slice(1).map(s => s.transportId), [
      "sharepoint.groupSite." + action, "sharepoint.localTerms." + action,
    ]);
    for (const held of primary.siblings.slice(1)) assert(!extraReads.some(r => r.transport.id === held.transportId));
    const t = registry.get(sibling.transportId)!;
    assert.ok(extraReads.some(r => r.transport.id === t.id));
    siteBranchPair(primary, sibling, t);
    assert.throws(() => siteBranchPair(primary, { ...sibling, authority: primary.authority }, t));
    assert.throws(() => siteBranchPair(primary, { ...sibling, sourceId: "beta:" + t.operationId }, t));
    assert.throws(() => siteBranchPair(primary, sibling, { ...t, preconditions: primary.preconditions }));
    assert.throws(() => siteBranchPair(primary, sibling, { ...t, scope: "Sites.Read.All" }));
  }
});

test("a parent group task needs an exact group reply and two distinct checked reads", () => {
  const source = site + "/sets/{set-id}/parentGroup";
  const get = { operationId: "sites.termStore.sets.GetParentGroup", parameters: [{ name: "$select" }, { name: "$expand" }],
    responses: { "2XX": { content: { "application/json": { schema: { $ref: "#/components/schemas/microsoft.graph.termStore.group" } } } } } };
  const proof = termTask("v1.0", source, { [source]: { get } }, registry);
  assert.ok("task" in proof && proof.task === "sharepoint.taxonomy.group");
  assert.deepEqual(proof.rights.slice(-2).map(r => r.id), ["sharepoint.taxonomy.set", "sharepoint.taxonomy.group"]);
  assert.ok("blocked" in termTask("v1.0", source, { [source]: { get: { ...get, responses: { "2XX": {} } } } }, registry));
});
