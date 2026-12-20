import assert from "node:assert/strict";
import test from "node:test";
import { locationReads } from "../../packages/graph/src/reads/onenote-locations.ts";
import { area } from "./areas/onenote.ts";
import { pageStream } from "./eligibility-onenote.ts";
import { families, type Evidence, type Source } from "./families.ts";
import { assertNoteParents, noteParentTasks } from "./provenance-note-parents.ts";
import { type resolveSources, trustedReads } from "./resolution.ts";

const graph = "microsoft.graph.";
const parents = { parentSection: ["onenoteSection", "section"], parentSectionGroup: ["sectionGroup", "section group"],
  parentNotebook: ["notebook", "notebook"] } as const;

function fixture() {
  const transports = structuredClone(trustedReads(locationReads));
  const decisions: ReturnType<typeof resolveSources> = [];
  const sources: Source[] = [];
  const evidence: Evidence = { sources, pageScopes: new Map(), models: new Map(), apiRequests: new Map() };
  const resources = new Map<string, string>();
  evidence.resourcePages = resources;
  const pages = new Map<string, string>();
  const schemas: Record<string, unknown> = {};
  const paths: Record<string, unknown> = {};
  for (const version of ["v1.0", "beta"]) {
    for (const [child, type, name, doc, second] of [
      ["page", "onenotePage", "page", "page-get", "parentSection"],
      ["section", "onenoteSection", "section", version === "beta" ? "section-get" : "onenotesection-get", "parentSectionGroup"],
      ["sectionGroup", "sectionGroup", "section group", "sectiongroup-get", "parentSectionGroup"],
    ] as const) {
      pages.set(doc, "Valid `expand` values for " + name + "s are `parentNotebook` and `" + second + "`.");
      const key = version + ":api/" + doc + ".md";
      const requests = new Set<string>();
      evidence.apiRequests?.set(key, requests);
      evidence.pageScopes.set(key, ["Notes.Read.All"]);
      const fields: Record<string, unknown> = {};
      schemas[graph + type] = { allOf: [{}, { properties: fields }] };
      for (const target of ["groups", "sites"]) {
        const slot = target === "groups" ? "group-id" : "site-id";
        const transportId = "onenote." + target + "." + child;
        const item = transports.find(t => t.id === transportId);
        const list = transports.find(t => t.id === transportId + "s");
        assert(item && list);
        const sourceId = version + ":" + item.operationId;
        const preflights = [target === "groups" ? "v1.0:me.ListMemberOf" : "v1.0:sites.site.GetSite"];
        decisions.push({ sourceId, transportId, kind: version === "beta" ? "alternate" : "selected", preflights });
        if (version === "v1.0") decisions.push({ sourceId: version + ":" + list.operationId, kind: "selected", transportId: list.id });
        const source = { kind: "operation", method: "GET", topic: "OneNote", subgroup: "onenote", selector: target,
          version, body: false, unusual: false, grouped: [], parameters: [slot, type + "-id", "$select", "$expand"] } as const;
        sources.push({ ...source, path: item.path, operationId: item.operationId, id: sourceId, documentation: [doc], scopes: [item.scope] });
        evidence.models?.set(sourceId, { response: graph + type, target: graph + type });
        requests.add("GET /" + target + "/{}/onenote/" + child + "s/{}");
        for (const relation of ["parentNotebook", second] as const) {
          const [parent, parentName] = parents[relation];
          const path = item.path + "/" + relation;
          const operationId = target + ".onenote." + child + "s.GetP" + relation.slice(1);
          const id = version + ":" + operationId;
          sources.push({ ...source, path, operationId, id, documentation: [], scopes: [] });
          decisions.push({ sourceId: id, kind: "pending" });
          evidence.models?.set(id, { response: graph + parent, target: graph + parent, parent: graph + type });
          const description = "The " + parentName + " that contains the " + name + ". Read-only.";
          fields[relation] = { description, "x-ms-navigationProperty": true,
            anyOf: [{ $ref: "#/components/schemas/" + graph + parent }, { type: "object", nullable: true }] };
          paths[path] = { get: { description }, description: "Provides operations to manage the " + relation + " property of the " + graph + type + " entity." };
          const resource = version + ":resources/" + (child === "page" && version === "v1.0" ? "page" : type.toLowerCase()) + ".md";
          const parentPage = version + ":resources/" + parent.toLowerCase() + ".md";
          resources.set(parentPage, (resources.get(parentPage) ?? "") + "\n|displayName|String|The name of the " + parentName + ".|");
          resources.set(resource, (resources.get(resource) ?? "") + "\n|" + relation + "|[" + parent + "](" + parent.toLowerCase() + ".md)|" + description + "|");
        }
      }
    }
  }
  const verify = () => {
    for (const version of ["v1.0", "beta"]) assertNoteParents(version, pages, paths, schemas);
    return noteParentTasks(families([{ ...area, rules: area.rules.filter(r => ["items", "navigation"].includes(r.id)) }], sources), decisions, evidence, transports);
  };
  return { sources, decisions, evidence, transports, paths, pages, resources, verify };
}

const id = "beta:groups.onenote.pages.GetParentSection";
test("OneNote parent names use the protected canonical item only, once per version and property", () => {
  const f = fixture();
  const result = f.verify();
  assert.equal(result.length, f.decisions.length);
  const projections = result.filter(r => r.kind === "projection");
  assert.equal(projections.length, 24);
  assert.equal(new Set(projections.map(r => r.sourceId)).size, 24);
  const task = projections.find(row => row.sourceId === id);
  assert.deepEqual(task?.projection, { source: "beta:groups.onenote.GetPages", field: "parentSection.displayName",
    scope: "Notes.Read.All", effect: "read", paging: "single", issuer: "v1.0:groups.onenote.ListPages" });
  assert.deepEqual(task?.preflights, ["v1.0:me.ListMemberOf"]);
  assert(!f.transports.some(t => t.path.includes("/parent")));
});

test("OneNote parent mappings reject source, authority, projection, expansion and membership drift", () => {
  for (const change of [
    (f: ReturnType<typeof fixture>) => f.evidence.models?.set(id, { response: graph + "sectionGroup" }),
    f => f.pages.delete("section-get"),
    f => f.resources.delete("v1.0:resources/sectiongroup.md"),
    f => f.evidence.pageScopes.set("beta:api/page-get.md#beta:groups.onenote.GetPages", ["Notes.Read"]),
    f => f.evidence.apiRequests?.delete("v1.0:api/page-get.md"),
    f => delete f.paths["/groups/{group-id}/onenote/pages/{onenotePage-id}/parentSection"],
    f => f.decisions.splice(f.decisions.findIndex(d => d.sourceId === "v1.0:groups.onenote.ListPages"), 1),
    f => Object.assign(f.decisions.find(d => d.sourceId === id) ?? {}, { kind: "excluded" }),
    f => Object.assign(f.decisions.find(d => d.sourceId === "v1.0:groups.onenote.GetPages") ?? {}, { preflights: [] }),
    ...[{ selector: "sites" }, { scopes: ["Notes.Read"] }, { parameters: ["$select"] }, { body: true },
      { path: "/groups/{group-id}/onenote/sections/{onenoteSection-id}/pages/{onenotePage-id}/parentSection" }]
      .map(change => (f: ReturnType<typeof fixture>) => Object.assign(f.sources.find(s => s.id === id) ?? {}, change)),
    ...[{ preconditions: "{}" }, { projection: "{}" }, { paging: "page" }, { scope: "Notes.Read" }, { authority: "onenote.sites.page" }]
      .map(change => (f: ReturnType<typeof fixture>) => Object.assign(f.transports.find(t => t.id === "onenote.groups.page") ?? {}, change)),
  ] satisfies ((f: ReturnType<typeof fixture>) => unknown)[]) {
    const f = fixture();
    assert.throws(() => { change(f); f.verify(); });
  }
});

test("OneNote parent navigation through an unchecked ancestor or principal remains pending", () => {
  const { sources, evidence } = fixture();
  const source = sources.find(s => s.id === id);
  assert(source?.kind === "operation");
  for (const prefix of ["/groups/{group-id}/sites/{site-id}", "/groups/{group-id}", "/sites/{site-id}", "/me", "/users/{user-id}"]) {
    const row: Source = { ...source, selector: prefix.split("/")[1] ?? "", path: prefix +
      "/onenote/sections/{onenoteSection-id}/pages/{onenotePage-id}/parentSection" };
    assert.equal(pageStream(row, evidence, new Set())?.kind, "pending");
  }
});
