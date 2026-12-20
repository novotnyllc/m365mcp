import { vocabularySources, vocabularyChecks } from "./sharepoint-vocabulary.proofs.ts";
import { heldVocabularies } from "../../../packages/graph/src/reads/site-vocabulary.ts";
import { evidenceReads, extraReads } from "../../../packages/graph/src/registry.ts";
import assert from "node:assert/strict";
import test from "node:test";
import { classify, review, type Source } from "../families.ts";
import { heldPagePlacements, heldSiteNavigation } from "../../../packages/graph/src/reads/site-navigation.ts";
import { heldBranchReads, pendingSiteReads, reads as currentReads } from "../../../packages/graph/src/reads/sharepoint.ts";
import { trustedReads } from "../resolution.ts";
import { placementHelper, siteNavigationPair, siteNavigationPairs } from "./sharepoint-navigation.proofs.ts";
import { area, assertEvidence, resolutions } from "./sharepoint.ts";

const reads = [...heldPagePlacements, ...heldSiteNavigation, ...currentReads, ...pendingSiteReads, ...heldBranchReads];

function operation(method: string, path: string, documentation: readonly string[] = [], version = "v1.0"): Source {
  return {
    kind: "operation", id: version + ":" + method + " " + path, version, topic: "SharePoint", subgroup: "sites", method, path,
    operationId: "sites.operation", documentation, scopes: [], body: method !== "GET", parameters: [], grouped: [],
    selector: "sites", unusual: false,
  };
}

function reference(method: string, path: string | null, documentation = "page", version = "v1.0"): Source {
  const request = method + " " + path;
  return {
    kind: "documentation", id: version + ":api/" + documentation + ".md#" + request, version, topic: "SharePoint", subgroup: "sites",
    method, path, request, documentation, scopes: ["Sites.Read.All"],
  };
}

function decide(row: Source) {
  const family = classify(area, row);
  assert(family, "unclassified " + row.id);
  return family;
}

const site = "/sites/{site-id}";
const groupSite = "/groups/{group-id}/sites/{site-id}";

test("owner and site selectors stay separate targets", () => {
  const paths = [site, groupSite, site + "/getByPath(path='{path}')", groupSite + "/getByPath(path='{path}')"];
  const families = paths.map(prefix => decide(operation("GET", prefix + "/lists/{list-id}/items")));
  assert(families.every(family => family.task === "list list items" && family.effect === "read" && family.status === undefined));
  assert.equal(new Set(families.map(family => family.target)).size, paths.length);
  assert.deepEqual(decide(operation("GET", site + "/lists/{list-id}/items")),
    { task: "list list items", target: "tenant > site > list", effect: "read" });
  assert.notEqual(decide(operation("GET", "/me/followedSites")).target, decide(operation("GET", "/users/{user-id}/followedSites")).target);
});

test("sharing, follow and destructive actions carry their own effects", () => {
  const item = site + "/lists/{list-id}/items/{listItem-id}";
  const rows = [
    operation("POST", item + "/createLink", ["listitem-createlink"]),
    operation("POST", item + "/permissions/{permission-id}/grant", ["permission-grant"]),
    operation("POST", item + "/driveItem/permissions/{permission-id}/revokeGrants", ["permission-revokegrants"]),
    operation("POST", "/me/followedSites/add", ["site-follow"]),
    operation("POST", "/me/followedSites/remove", ["site-unfollow"]),
    operation("POST", site + "/recycleBin/items/delete", ["recyclebin-delete"]),
    operation("POST", site + "/pages/{baseSitePage-id}/microsoft.graph.sitePage/publish", ["sitepage-publish"]),
  ];
  assert.deepEqual(rows.map(row => decide(row).effect),
    ["share", "share", "revoke access", "follow", "unfollow", "permanently delete", "publish"]);
  const sitePermission = decide(operation("GET", site + "/permissions", ["site-list-permissions"]));
  assert.equal(sitePermission.status, "review");
  assert.match(sitePermission.reason ?? "", /Sites\.FullControl\.All/);
});

test("app-only and admin-only exclusions need pinned evidence on the exact route", () => {
  const all = decide(operation("GET", "/sites/getAllSites()"));
  assert.equal(all.status, "excluded");
  assert.equal(all.status === "excluded" && all.evidence, "https://learn.microsoft.com/en-us/graph/api/site-getallsites?view=graph-rest-1.0");
  const delta = decide(reference("GET", "/sites/delta", "site-delta", "beta"));
  assert.equal(delta.status === "excluded" && delta.evidence, "site-delta");
  const grouped = decide(operation("GET", "/groups/{group-id}/sites/getAllSites()"));
  assert.equal(grouped.status, "review");
  assert.match(grouped.reason ?? "", /not treated as app-only/);
  const archive = decide(operation("POST", site + "/archive", ["site-archive"], "beta"));
  assert.equal(archive.status === "excluded" && archive.evidence, "site-archive");
  const variant = decide(operation("POST", groupSite + "/archive", [], "beta"));
  assert.equal(variant.status, "review");
  assert.match(variant.reason ?? "", /not treated as admin-only/);
});

test("migration routes are excluded only with a matching page", () => {
  const tasks = "/solutions/sharePoint/migrations/crossOrganizationMigrationTasks";
  const documented = decide(operation("GET", tasks + "/{sharePointMigrationTask-id}", ["sharepointmigrationtask-get"], "beta"));
  assert.equal(documented.status === "excluded" && documented.evidence, "sharepointmigrationtask-get");
  const bare = decide(operation("GET", tasks, [], "beta"));
  assert.equal(bare.status, "review");
  assert.match(bare.reason ?? "", /without a matching reference page/);
});

test("profile data, protection and undocumented writes go to review", () => {
  const flagged: readonly [Source, RegExp][] = [
    [operation("GET", site + "/createdByUser/mailboxSettings"), /People review/],
    [operation("GET", site + "/informationProtection/bitlocker/recoveryKeys"), /information protection/],
    [operation("PATCH", site + "/lists/{list-id}"), /generated write/],
    [operation("POST", "/sites"), /Sites\.Create\.All/],
    [reference("GET", site + "/contentTypes/getCompatibleHubContentTypes"), /spells a segment differently/],
    [reference("GET", "/sites/contoso.sharepoint.com"), /literal example/],
    [reference("GET", site + "/lists/{list-id}/permissions/"), /trailing slash/],
    [reference("DELETE", site + "/lists/{list-id}/items/{item-id}/{permission-id}", "listitem-delete-permissions", "beta"), /malformed/],
  ];
  for (const [row, reason] of flagged) {
    const family = decide(row);
    assert.equal(family.status, "review", row.id);
    assert.match(family.reason ?? "", reason, row.id);
  }
});

test("unknown owners, segments and methods stay unclassified", () => {
  const unknown = [
    operation("GET", site + "/unknown"), operation("GET", "/drives/{drive-id}/lists"), operation("GET", "/me/sites"),
    operation("PUT", site + "/lists"), operation("POST", site + "/lists/$count"), operation("GET", site + "/lists/{list-id}/createLink"),
    operation("GET", "/sites/contoso.sharepoint.com"), operation("GET", site + "/constructor"), operation("GET", "/sites"  + "/getAllSites()/extra"),
    operation("DELETE", site + "/lists/{list-id}/items/{item-id}/{permission-id}"), reference("GET", null),
  ];
  for (const row of unknown) assert.equal(classify(area, row), undefined, row.id);
  assert.throws(() => review(area, [operation("GET", site + "/unknown")]), /unclassified/);
  assert.equal(classify(area, { ...operation("GET", site + "/lists"), topic: "OneNote" }), undefined);
});

test("each SharePoint read has a distinct right, an exact source and a complete producer chain", () => {
  const contracts = trustedReads(reads);
  const byId = new Map(reads.map(entry => [entry.operation.op, entry]));
  assert.equal(new Set(resolutions.map(r => r.sourceId)).size, resolutions.length);
  for (const transport of contracts) {
    assert.equal(transport.method, "GET");
    assert.equal(transport.scope, transport.path.includes("/termStore") ? "TermStore.Read.All" : "Sites.Read.All");
    const { path, version, operationId } = transport;
    const sourceId = operationId.startsWith(version + ":api/") ? operationId : version + ":" + operationId;
    const primary = resolutions.find(r => r.sourceId === sourceId);
    assert(primary && primary.kind !== "excluded");
    const selected = [primary, ...primary.siblings ?? []].find(r => r.transportId === transport.id);
    assert(selected && (selected.kind === "selected" || selected.kind === "omission"));
    assert.equal(selected.transportId, transport.id);
    assert.equal(selected.path, selected.kind === "omission" ? path.replace(/\{[\w-]+\}/g, "{}") : path);
    assert.equal(selected.documentation, transport.documentation);
    const read = byId.get(transport.id);
    assert(read);
    const rules = read.references?.consumes ?? {};
    const { ids = {}, termSet, navigation, placement } = JSON.parse(transport.preconditions);
    const bound = Object.values(ids);
    if (placement) {
      assert(transport.path.includes("/webparts/{webpart-index}"));
      bound.push("partId");
    }
    if (navigation?.position) {
      assert.equal(transport.id, "sharepoint.pages.columnPartsAt");
      bound.push("sectionId", "columnId");
    }
    if (termSet) {
      assert.equal(transport.id, "sharepoint.taxonomy.set");
      bound.push("groupId");
    }
    assert.deepEqual(Object.keys(rules).sort(), bound.sort());
    for (const rule of Object.values(rules)) {
      for (const from of rule.from) {
        const producer = byId.get(from)?.references;
        assert(producer?.produces);
        assert.equal(producer.produces.kind, rule.kind);
        if (rule.global) assert.equal(path, "/sites/{site-id}");
        else assert.deepEqual([...(rule.parents ?? [])].sort(), [...producer.parents].sort());
      }
    }
    if (read.references?.produces?.kind === "sharepoint.site") {
      assert.equal(JSON.parse(transport.preconditions).tenantSite, true);
    }
  }
});

test("stable and beta SharePoint pairs preserve selector, scope, authority, projection and paging", () => {
  for (const alias of resolutions) {
    if (alias.kind !== "alternate") continue;
    assert.equal(alias.version, "beta");
    const sourceId = alias.sourceId.replace(/^beta:/, "v1.0:");
    const primary = resolutions.find(r => r.sourceId === sourceId);
    assert(primary && (primary.kind === "selected" || primary.kind === "omission"));
    const { siblings, ...stable } = primary;
    if (siblings && vocabularySources.has(primary.sourceId)) {
      const action = primary.transportId.split(".").at(-1)!;
      assert.deepEqual(siblings.map(s => s.transportId), [
        ...(action === "term" ? ["sharepoint.taxonomy.descendant"] : []),
        "sharepoint.groupSite." + action, "sharepoint.localTerms." + action,
      ]);
    } else if (siblings && siteNavigationPairs.has(primary.sourceId)) {
      assert.deepEqual([primary.transportId, ...siblings.map(s => s.transportId)], siteNavigationPairs.get(primary.sourceId));
    } else if (siblings) {
      assert.deepEqual([primary.transportId, ...siblings.map(s => s.transportId)], primary.transportId === "sharepoint.items.get"
        ? ["sharepoint.items.get", "sharepoint.items.title"] : ["sharepoint.taxonomy.term", "sharepoint.taxonomy.descendant"]);
    }
    assert.deepEqual(alias, { ...stable, kind: "alternate", version: "beta", sourceId: alias.sourceId, reason: alias.reason });
  }
});

test("only identified term set and pin or reuse definition mutations leave the productivity catalog", () => {
  function source(method: string, version: string, path: string, operationId: string): Source {
    const row = operation(method, path, [], version);
    assert(row.kind === "operation");
    return { ...row, operationId, id: version + ":" + operationId, body: method === "POST" || method === "PATCH" };
  }
  const store = site + "/termStore";
  const set = store + "/sets/{set-id}";
  const relations = set + "/terms/{term-id}/relations";
  const nested = groupSite + "/termStores/{store-id}/sets/{set-id}/parentGroup/sets/{set-id1}/children/{term-id}/relations/{relation-id}";
  const changes = [
    source("POST", "v1.0", store + "/groups/{group-id}/sets", "sites.termStore.groups.CreateSets"),
    source("PATCH", "beta", "/termStore/sets/{set-id}", "termStore.UpdateSets"),
    source("DELETE", "v1.0", nested, "groups.sites.termStores.sets.parentGroup.sets.children.DeleteRelations"),
    source("POST", "beta", relations, "sites.termStore.sets.terms.CreateRelations"),
  ];
  for (const row of changes) {
    const result = decide(row);
    assert(result.status === "excluded");
    assert.match(result.evidence, /resources\/termstore-(set|relation)\?view=graph-rest-/);
    assert.equal(result.evidence.endsWith("beta"), row.version === "beta");
    assert.notEqual(decide({ ...row, id: "unrelated" }).status, "excluded");
    assert(row.kind === "operation");
    assert.notEqual(decide({ ...row, body: !row.body }).status, "excluded");
  }
  for (const row of [
    source("GET", "beta", relations, "sites.termStore.sets.terms.ListRelations"),
    source("PATCH", "v1.0", set + "/terms/{term-id}", "sites.termStore.sets.UpdateTerms"),
    source("POST", "v1.0", set + "/children", "sites.termStore.sets.CreateChildren"),
    source("POST", "v1.0", store + "/groups", "sites.termStore.CreateGroups"),
    source("POST", "v1.0", site + "/lists/{list-id}/columns", "sites.lists.CreateColumns"),
    source("PATCH", "v1.0", site + "/lists/{list-id}/items/{listItem-id}/fields", "sites.lists.items.UpdateFields"),
    source("DELETE", "v1.0", site + "/contentTypes/{contentType-id}", "sites.DeleteContentTypes"),
    source("DELETE", "beta", nested, "groups.sites.termStores.sets.parentGroup.sets.children.DeleteRelations"),
    reference("POST", "/sites/{}/termStore/sets/{}/relations", "termstore-relation-post"),
  ]) assert.notEqual(decide(row).status, "excluded", row.id);
});

test("taxonomy decisions require the pinned resource and the exact request, response, target and parent", () => {
  const path = site + "/termStore/groups/{group-id}/sets";
  const operationId = "sites.termStore.groups.CreateSets";
  const source = { ...operation("POST", path), operationId, id: "v1.0:" + operationId };
  const set = "microsoft.graph.termStore.set";
  const model = { request: set, response: set, target: set + "CollectionResponse", parent: "microsoft.graph.termStore.group" };
  const page = "Namespace: microsoft.graph.termStore\nThe set contains a collection of hierarchical terms.";
  const evidence = {
    sources: [source], pageScopes: new Map(), models: new Map([[source.id, model]]),
    resourcePages: new Map([["v1.0:resources/termstore-set.md", page]]),
  };
  assertEvidence(evidence);
  for (const key of Object.keys(model)) {
    const models = new Map([[source.id, { ...model, [key]: "microsoft.graph.termStore.term" }]]);
    assert.throws(() => assertEvidence({ ...evidence, models }), /taxonomy model/);
  }
  assert.throws(() => assertEvidence({ ...evidence, models: new Map() }), /taxonomy model/);
  assert.throws(() => assertEvidence({ ...evidence,
    resourcePages: new Map([["beta:resources/termstore-set.md", page]]) }), /taxonomy definition/);
});

test("site term navigation requires reciprocal, versioned request and schema evidence with separate rights", () => {
  const siteStore = site + "/termStore";
  const direct = siteStore + "/sets/{set-id}/terms/{term-id}";
  const grouped = siteStore + "/groups/{group-id}/sets/{set-id}/terms/{term-id}";
  for (const version of ["v1.0", "beta"]) {
    const doc = "termstore-term-get";
    const page = version + ":api/" + doc + ".md";
    const scopes = ["TermStore.Read.All", "TermStore.ReadWrite.All"];
    const routes = [direct, grouped].map((path, index) => {
      const row = operation("GET", path, [doc], version);
      assert(row.kind === "operation");
      const operationId = "sites.termStore." + (index ? "groups." : "") + "sets.GetTerms";
      return { ...row, id: version + ":" + operationId, operationId, scopes, grouped: [index ? direct : grouped],
        parameters: ["site-id", ...(index ? ["group-id"] : []), "set-id", "term-id", "$select", "$expand"] };
    });
    const term = "microsoft.graph.termStore.term";
    const model = { response: term, target: term, parent: "microsoft.graph.termStore.set" };
    const requests = routes.map(r => "GET " + r.path.replace(/\{[\w-]+\}/g, "{}"));
    const evidence = {
      sources: routes, groupSchemas: new Map(routes.map(r => [r.id, "same"])), pageScopes: new Map([[page, scopes]]),
      apiRequests: new Map([[page, new Set(requests)]]), models: new Map(routes.map(r => [r.id, model])),
    };
    assertEvidence(evidence);
    const [plain, explicit] = routes;
    assert(plain && explicit);
    const proofs = routes.map(r => resolutions.find(p => p.sourceId === r.id));
    const [a, b] = proofs;
    assert(a && b && a.kind !== "excluded" && b.kind !== "excluded");
    assert.equal(a.projection, b.projection);
    assert.equal(b.authority, "sharepoint.taxonomy.groupTerm");
    assert.equal(b.paging, "single");
    assert.notEqual(a.preconditions, b.preconditions);
    assert.notEqual(a.authority, b.authority);
    for (const change of [
      { grouped: [] }, { body: true }, { selector: "groups" }, { scopes: ["TermStore.ReadWrite.All"] },
      { parameters: plain.parameters }, { path: direct }, { method: "POST" },
    ]) assert.throws(() => assertEvidence({ ...evidence, sources: [plain, { ...explicit, ...change }] }));
    assert.throws(() => assertEvidence({ ...evidence, apiRequests: new Map([[page, new Set(requests.slice(0, 1))]]) }));
    assert.throws(() => assertEvidence({ ...evidence, groupSchemas: new Map([[plain.id, "a"], [explicit.id, "b"]]) }));
    assert.throws(() => assertEvidence({ ...evidence, models: new Map([[plain.id, model], [explicit.id, { ...model, parent: term }]]) }));
  }
});

test("independent site navigation siblings cannot substitute an issuer, scope, query or projection", () => {
  assert.equal(siteNavigationPairs.size, 6);
  for (const [id, [, sibling]] of siteNavigationPairs) {
    const primary = resolutions.find(r => r.sourceId === id);
    assert(primary && primary.kind === "selected");
    const second = primary.siblings?.[0];
    const transport = heldSiteNavigation.find(r => r.transport.id === sibling)?.transport;
    assert(second && transport);
    siteNavigationPair(primary, second, transport);
    for (const change of [{ scope: "Sites.ReadWrite.All" }, { authority: primary.authority }, { projection: "{}" },
      { preconditions: primary.preconditions }, { path: "/sites/root" }, { paging: "all" }]) {
      assert.throws(() => siteNavigationPair(primary, { ...second, ...change }, { ...transport, ...change }));
    }
  }
});

test("operation alternates require the same documented request, dedicated scope, parent and response per version", () => {
  for (const version of ["v1.0", "beta"]) {
    const operationId = "sites.lists.GetOperations";
    const path = "/sites/{site-id}/lists/{list-id}/operations/{richLongRunningOperation-id}";
    const row = operation("GET", path, ["richlongrunningoperation-get"], version);
    assert(row.kind === "operation");
    const source = { ...row, id: version + ":" + operationId, operationId, scopes: ["Sites.Read.All"],
      parameters: ["site-id", "list-id", "richLongRunningOperation-id", "$select", "$expand"] };
    const model = { parent: "microsoft.graph.list", target: "microsoft.graph.richLongRunningOperation",
      response: "microsoft.graph.richLongRunningOperation" };
    const page = version + ":api/richlongrunningoperation-get.md";
    const evidence = { sources: [source], pageScopes: new Map([[page, source.scopes]]),
      apiRequests: new Map([[page, new Set(["GET /sites/{}/lists/{}/operations/{}"])]]), models: new Map([[source.id, model]]) };
    assertEvidence(evidence);
    assert.throws(() => assertEvidence({ ...evidence, pageScopes: new Map([[page, ["Sites.Manage.All"]]]) }));
    assert.throws(() => assertEvidence({ ...evidence, apiRequests: new Map([[page, new Set(["GET /sites/{}/operations/{}"])]]) }));
    for (const change of [{ selector: "groups" }, { parameters: ["site-id"] }, { body: true }]) {
      assert.throws(() => assertEvidence({ ...evidence, sources: [{ ...source, ...change }] }));
    }
    for (const change of [{ parent: "microsoft.graph.site" }, { response: "microsoft.graph.list" }]) {
      assert.throws(() => assertEvidence({ ...evidence, models: new Map([[source.id, { ...model, ...change }]]) }));
    }
  }
});

test("position checks require the exact indexed part issuer, scope and before-and-after helper", () => {
  const registry = new Map(heldPagePlacements.map(r => [r.transport.id, r.transport]));
  const checks = heldPagePlacements.filter(r => r.transport.documentation === "webpart-getposition");
  assert.equal(checks.length, 2);
  for (const { transport } of checks) {
    const helper = placementHelper(transport, registry);
    assert.equal(helper, transport.operationId.replace("webpart-getposition", "webpart-get").replace("/getPositionOfWebPart", ""));
    assert.throws(() => placementHelper(transport, new Map()));
    const issuer = heldPagePlacements.find(r => r.transport.operationId === helper)?.transport;
    assert(issuer);
    assert.throws(() => placementHelper(transport, new Map([[issuer.id, { ...issuer, path: "/sites/root" }]])));
    assert.throws(() => placementHelper({ ...transport, preconditions: "{}" }, registry));
  }
});

test("local taxonomy siblings and the exact group root require separately held authority and type-matched receipts", () => {
  const registry = new Map(evidenceReads.map(r => [r.transport.id, r.transport]));
  assert.equal(heldVocabularies.length, 23);
  for (const entry of heldVocabularies) {
    const t = entry.transport;
    assert(evidenceReads.includes(entry) && !extraReads.includes(entry));
    const p = JSON.parse(t.preconditions);
    assert.equal(t.method, "GET");
    assert.equal(t.scope, t.target === "groups" ? "Sites.Read.All" : "TermStore.Read.All");
    assert(!/parentSiteId|properties|description|fromTerm|toTerm/.test(t.projection));
    assert.deepEqual(p.vocabulary.keys, Object.keys(p.consumes));
    for (const rule of Object.values(entry.references!.consumes!)) {
      for (const id of rule.from) {
        const issuer = evidenceReads.find(r => r.transport.id === id)?.references;
        assert.deepEqual(issuer?.produces?.kind, rule.kind);
        assert.deepEqual([...(issuer?.parents ?? [])].sort(), [...rule.parents ?? []].sort());
      }
    }
    vocabularyChecks(t, registry);
    assert.throws(() => vocabularyChecks(t, new Map()));
    assert.throws(() => vocabularyChecks({ ...t, preconditions: "{}" }, registry));
  }
});
