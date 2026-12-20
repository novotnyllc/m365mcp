import assert from "node:assert/strict";
import test from "node:test";
import { evidenceReads } from "../../packages/graph/src/registry.ts";
import { locationMediaReads } from "../../packages/graph/src/reads/onenote-locations.ts";
import { resolutions } from "./areas/onenote.ts";
import type { Source } from "./families.ts";
import { noteLocationLinks } from "./provenance-note-location.ts";
import { mediaEvidence } from "./resolution-media.ts";
import { trustedReads, type Transport } from "./resolution.ts";

const targets = ["groups", "sites"];
const pages = new Map(["page-get", "resource-get"].map(slug => ["v1.0:api/" + slug + ".md", ["Notes.Read.All"]]));
const documents = new Map([
  ["onenote-api-overview.md", ["following format for all calls to the OneNote API", "https://graph.microsoft.com/{version}/{location}/onenote/",
    "`v1.0` is for stable production code.", ...targets.map(t =>
      "https://graph.microsoft.com/{version}/" + t + "/{id}/onenote/{notebooks | sections | sectionGroups | pages}")].join("\n")],
  ["../api/page-get.md", targets.map(t => "GET /" + t + "/{id}/onenote/pages/{id}").join("\n")],
  ["../api/resource-get.md", targets.map(t => "GET /" + t + "/{id}/onenote/resources/{id}/content").join("\n")],
  ["page.md", "|content|Stream|The page's HTML content.|"],
  ["../../../concepts/onenote-get-content.md", ["All GET requests start with the [service root URL](/graph/api/resources/onenote-api-overview#root-url)",
    "`../pages/{page-id}/content[?includeIDs]`", "`../resources/{resource-id}/$value`"].join("\n")],
  ["../../../concepts/onenote-input-output-html.md",
    "| data-fullres-src | The endpoint for the version of the image resource that was originally embedded in the page.\n| data | The endpoint for the file resource."],
]);
const file = (name: string) => documents.get(name) ?? "";
function source(t: Transport): Extract<Source, { kind: "operation" }> {
  return { kind: "operation", id: t.version + ":" + t.operationId, version: t.version, operationId: t.operationId,
    method: t.method, path: t.path, topic: "OneNote", subgroup: "media", selector: t.target, scopes: [t.scope], body: false,
    documentation: [t.documentation], parameters: Array.from(t.path.matchAll(/\{([\w-]+)\}/g), m => m[1] ?? ""),
    grouped: [], unusual: false };
}

test("only v1.0 roots with both a documented content path and exact pinned stream evidence can supply page text", () => {
  const sources = locationMediaReads.map(({ transport }) => {
    const row = source(transport);
    return transport.documentation === "page-get" ? { ...row, documentation: [], scopes: [] } : row;
  });
  const groupSchemas = new Map(sources.map(s => [s.id, "35bd700c781f7adaa4ca970412278ac3b8c7550629610c716a5e8df8d53d5b2e"]));
  const evidence = { sources, groupSchemas, pageScopes: pages };
  assert.deepEqual(noteLocationLinks(file, evidence).map(r => r.source.id), targets.map(t => "v1.0:" + t + ".onenote.GetPagesContent"));
  for (const name of documents.keys()) assert.throws(() => noteLocationLinks(k => k === name ? "" : file(k), evidence));
  for (const key of ["groups/{id}", "sites/{id}", "pages/{page-id}/content", "includeIDs"]) {
    assert.throws(() => noteLocationLinks(k => file(k).replaceAll(key, "other"), evidence));
  }
  for (const change of [{ selector: "users" }, { version: "beta" }, { parameters: [] }, { method: "PUT" }, { body: true }]) {
    assert.throws(() => noteLocationLinks(file, { ...evidence, sources: sources.map(s => ({ ...s, ...change })) }));
  }
  assert.throws(() => noteLocationLinks(file, { ...evidence, groupSchemas: new Map() }));
  assert.throws(() => noteLocationLinks(file, { ...evidence, pageScopes: new Map() }));
});

test("media selections require independently authorized location, page producer and exact same-root preflights", () => {
  const registry = new Map(trustedReads(evidenceReads).map(t => [t.id, t]));
  for (const t of trustedReads(locationMediaReads)) {
    const row = source(t);
    const decision = resolutions.find(d => d.sourceId === row.id);
    assert.ok(decision?.kind === "selected" && decision.transportId === t.id);
    assert.equal(decision.scope, "Notes.Read.All");
    assert.equal(decision.preconditions, t.preconditions);
    assert.equal(resolutions.some(d => d.sourceId === "beta:" + row.operationId), false);
    const op = "onenote." + t.target + ".";
    const names = [t.target === "groups" ? "mail.groups.memberships" : "sharepoint.sites.get", op + "page",
      ...(t.documentation === "resource-get" ? [op + "text"] : [])];
    const available = new Map(pages);
    const checks = new Map(names.map(name => {
      const contract = registry.get(name);
      assert.ok(contract);
      const given = source(contract);
      const check = name === op + "page" ? { ...given, parameters: [...given.parameters, "$select", "$expand"] } : given;
      available.set("v1.0:api/" + contract.documentation + ".md", [contract.scope]);
      return [check.id, { source: check, group: { status: "review", effect: "read" } }];
    }));
    const lookup = (key: string) => checks.get(key);
    assert.deepEqual(mediaEvidence(t, row, registry, lookup, available), [...checks.keys()]);
    for (const key of checks.keys()) {
      assert.throws(() => mediaEvidence(t, row, registry, id => id === key ? undefined : lookup(id), available));
    }
    const missing = new Map(registry);
    missing.delete(op + "pages");
    assert.throws(() => mediaEvidence(t, row, missing, lookup, available));
    assert.throws(() => mediaEvidence(t, row, registry, lookup, new Map()));
    const p = JSON.parse(t.preconditions);
    for (const changed of [{ consumes: {} }, { binaryHelpers: [] }, { noteLocation: {} }]) {
      assert.throws(() => mediaEvidence({ ...t, preconditions: JSON.stringify({ ...p, ...changed }) }, row, registry, lookup, available));
    }
  }
});
