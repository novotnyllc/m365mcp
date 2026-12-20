import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { template } from "./docs.ts";
import type { Evidence, families } from "./families.ts";
import type { resolveSources, Transport } from "./resolution.ts";

type Decision = ReturnType<typeof resolveSources>[number];
const notebook = { key: "parentNotebook", type: "notebook", name: "notebook" };
const group = { key: "parentSectionGroup", type: "sectionGroup", name: "section group" };
const section = { key: "parentSection", type: "onenoteSection", name: "section" };
const children = [
  { key: "page", type: "onenotePage", name: "page", parent: section, doc: "page-get" },
  { key: "section", type: "onenoteSection", name: "section", parent: group, doc: "onenotesection-get" },
  { key: "sectionGroup", type: "sectionGroup", name: "section group", parent: group, doc: "sectiongroup-get" },
];
function doc(slug: string, version: string) {
  return version === "beta" && slug === "onenotesection-get" ? "section-get" : slug;
}

function record(value: unknown): Record<string, unknown> {
  assert(value && typeof value === "object" && !Array.isArray(value));
  return value as Record<string, unknown>;
}

// The generated navigation and the documented expansion must name the same
// single-valued property of this exact child. Neither URL grouping nor a
// response type alone identifies the relation.
export function assertNoteParents(version: string, pages: Map<string, string>, paths: Record<string, unknown>,
  schemas: Record<string, unknown>) {
  const base = "#/components/schemas/microsoft.graph.";
  for (const child of children) {
    const slug = doc(child.doc, version);
    const plural = child.name + "s";
    assert(pages.get(slug)?.includes("Valid `expand` values for " + plural +
      " are `parentNotebook` and `" + child.parent.key + "`."), "review OneNote expansion " + slug);
    const parts = record(schemas["microsoft.graph." + child.type]).allOf;
    assert(Array.isArray(parts));
    const fields = record(record(parts[1]).properties);
    for (const parent of [notebook, child.parent]) {
      const description = "The " + parent.name + " that contains the " + child.name + ". Read-only.";
      const property = record(fields[parent.key]);
      assert.equal(property["x-ms-navigationProperty"], true);
      assert.deepEqual(property.anyOf, [{ $ref: base + parent.type }, { type: "object", nullable: true }]);
      assert.equal(String(property.description).replaceAll("  ", " "), description);
      for (const location of ["group", "site"]) {
        const path = "/" + location + "s/{" + location + "-id}/onenote/" + child.key + "s/{" + child.type + "-id}/" + parent.key;
        const item = record(paths[path]);
        assert.equal(item.description, "Provides operations to manage the " + parent.key +
          " property of the microsoft.graph." + child.type + " entity.");
        assert.equal(String(record(item.get).description).replaceAll("  ", " "), description);
      }
    }
  }
}

// Locked ordered item reads and their location-bound issuers include the
// hidden role checks, projection, preconditions, query, paging and helpers.
const digest = "e529048a5856af1a75a7ba66cf6307ef7ccf5425a6dc0aeadd1f31999a3b0e91";
export function noteParentTasks(groups: ReturnType<typeof families>, decisions: readonly Decision[],
  evidence: Evidence, transports: readonly Transport[]) {
  const contracts = transports.filter(t => /^onenote\.(groups|sites)\.(sectionGroup|section|page)s?$/.test(t.id))
    .sort((a, b) => a.id < b.id ? -1 : 1);
  assert.equal(createHash("sha256").update(JSON.stringify(contracts)).digest("hex"), digest, "review OneNote parent contracts");
  const rows = new Map(groups.filter(g => g.topic === "OneNote").flatMap(g =>
    g.members.map(({ source, rule }) => [source.id, { source, rule, g }] as const)));
  const byId = new Map(decisions.map(d => [d.sourceId, d]));
  const tasks = new Map<string, Decision>();
  for (const target of ["groups", "sites"]) {
    const location = target === "groups" ? "group" : "site";
    const slot = location + "-id";
    const owner = "OneNote of " + location + " by ID > ";
    for (const child of children) {
      const collection = child.key + "s";
      const op = target + ".onenote.Get" + collection[0]?.toUpperCase() + collection.slice(1);
      const id = "onenote." + target + "." + child.key;
      const path = "/" + target + "/{" + slot + "}/onenote/" + collection + "/{" + child.type + "-id}";
      const read = contracts.find(t => t.id === id);
      const selected = byId.get("v1.0:" + op);
      assert(read && read.operationId === op && read.path === path && read.paging === "single" &&
        read.authority === id && read.method === "GET" && read.target === target && read.effect === "read" &&
        read.scope === "Notes.Read.All" && selected?.kind === "selected" && selected.transportId === id);
      const scope = read.scope;
      const issuer = "v1.0:" + target + ".onenote.List" + collection[0]?.toUpperCase() + collection.slice(1);
      const producer = byId.get(issuer);
      assert(producer?.kind === "selected" && producer.transportId === id + "s");
      assert.deepEqual(selected.preflights, [target === "groups" ? "v1.0:me.ListMemberOf" : "v1.0:sites.site.GetSite"]);
      const args = [slot, child.type + "-id", "$select", "$expand"];
      for (const version of ["v1.0", "beta"]) {
        const canonical = version + ":" + op;
        const item = rows.get(canonical);
        const anchor = byId.get(canonical);
        const page = doc(child.doc, version);
        const reference = version + ":api/" + page + ".md";
        const type = "microsoft.graph." + child.type;
        const model = evidence.models?.get(canonical);
        assert(anchor?.kind === (version === "beta" ? "alternate" : "selected") && anchor.transportId === id &&
          item?.g.status === "review" && item.g.effect === "read" && item.rule === "items" &&
          item.g.target === owner + child.name && item.g.task === "get " + child.name &&
          item.source.kind === "operation" && item.source.version === version && item.source.operationId === op &&
          item.source.method === "GET" && item.source.path === path && item.source.selector === target && !item.source.body &&
          item.source.scopes.includes(scope) && item.source.documentation.includes(page) &&
          (evidence.pageScopes.get(reference + "#" + canonical) ?? evidence.pageScopes.get(reference))?.includes(scope) &&
          evidence.apiRequests?.get(reference)?.has(template("GET", path)) &&
          model?.response === type && model.target === type && !model.collection && !model.request,
        "review canonical OneNote parent read " + canonical);
        assert.deepEqual(item.source.parameters, args);
        for (const parent of [notebook, child.parent]) {
          const operation = target + ".onenote." + collection + ".GetP" + parent.key.slice(1);
          const sourceId = version + ":" + operation;
          const row = rows.get(sourceId);
          const relation = evidence.models?.get(sourceId);
          const expected = "microsoft.graph." + parent.type;
          assert(row?.g.status === "review" && row.rule === "navigation" && row.g.effect === "read" &&
            row.g.target === item.g.target && row.g.task === "get parent " + parent.name + " of " + child.name &&
            row.source.kind === "operation" && row.source.version === version && row.source.operationId === operation &&
            row.source.method === "GET" && row.source.path === path + "/" + parent.key && row.source.selector === target &&
            !row.source.body && !row.source.scopes.length && !row.source.documentation.length &&
            !evidence.operationEvidence?.has(sourceId) && byId.get(sourceId)?.kind === "pending" &&
            relation?.parent === type && relation.target === expected && relation.response === expected &&
            !relation.request && !relation.collection, "review OneNote parent relation " + sourceId);
          assert.deepEqual(row.source.parameters, args);
          const childPage = version + ":resources/" + (child.key === "page" && version === "v1.0" ? "page" : child.type.toLowerCase()) + ".md";
          const parentPage = version + ":resources/" + parent.type.toLowerCase() + ".md";
          const description = "|The " + parent.name + " that contains the " + child.name + ". Read-only.|";
          const lines = evidence.resourcePages?.get(childPage)?.split("\n");
          assert(lines?.some(line => line.startsWith("|" + parent.key + "|") &&
            line.replaceAll("  ", " ").includes("](" + parent.type.toLowerCase() + ".md)" + description)) &&
            evidence.resourcePages?.get(parentPage)?.includes("|displayName|String|The name of the " + parent.name + "."),
          "review OneNote parent name " + sourceId);
          const field = parent.key + ".displayName";
          tasks.set(sourceId, { sourceId, kind: "projection", transportId: read.id, evidence: [reference, childPage, parentPage].join(", "),
            projection: { source: canonical, field, issuer, scope, paging: "single", effect: "read" },
            reason: "Use " + field + " from " + canonical + " through the selected v1.0 single-item GET with " + scope +
              " and the same verified " + location + " and protected " + child.name + ". " +
              (parent === group ? "A missing parent group projects null. " : "") +
              "The generated navigation URL grants no authority.", preflights: selected.preflights });
        }
      }
    }
  }
  assert.equal(tasks.size, 24);
  return decisions.map(d => tasks.get(d.sourceId) ?? d);
}
