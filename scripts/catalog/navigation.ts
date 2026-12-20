// Offline evidence only. Run with a directory of pinned public inputs and the
// JSON from --resolutions. A matching wire signature never resolves an entry.
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { createHash } from "node:crypto";
import { mkdtempSync, readFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { pathToFileURL } from "node:url";
import { JSON_SCHEMA, load } from "js-yaml";
import type { Transport } from "./resolution.ts";

type Version = "v1.0" | "beta";
type Parameter = { schema?: { type?: string; format?: string }; in?: string; name?: string; required?: boolean; "x-ms-docs-key-type"?: string };
type Get = { operationId: string; parameters?: Parameter[]; responses: Record<string, unknown>; requestBody?: unknown;
  "x-ms-pageable"?: unknown; security?: unknown; deprecated?: boolean };
type Path = { get?: Get; parameters?: Parameter[]; "x-ms-docs-grouped-path"?: string[] };
type Decision = { sourceId: string; kind: string; transportId?: string };
type Relation = { via: "worksheet" | "group" | "parentGroup" | "setChild" | "termChild";
  path: string; remove: string; type: string; rename?: [string, string]; requirement: string };
const workbook = "/drives/{drive-id}/items/{driveItem-id}/workbook";
const site = "/sites/{site-id}";
const team = "/groups/{group-id}" + site;
const stores = (version: Version) => [
  ...[site, team].map(p => p + "/termStore"),
  ...(version === "beta" ? ["/termStore"] : [site, team].map(p => p + "/termStores/{store-id}")),
];
const below = (p: string, root: string) => p === root || p.startsWith(root + "/");

// Remove just one checked edge. Keep all following selectors, function
// overloads, arguments and relation directions verbatim, including their case.
export function navigationEdge(version: Version, path: string): Relation | undefined {
  const sheet = "/worksheets/{workbookWorksheet-id}";
  if (below(path, workbook + sheet + "/tables/{workbookTable-id}")) {
    return { via: "worksheet", path: workbook + path.slice(workbook.length + sheet.length),
      remove: "workbookWorksheet-id", type: "workbookWorksheet",
      requirement: "Issue the table by workbook-unique ID and verify its worksheet ID in the same drive, item and session." };
  }
  const store = stores(version).find(s => below(path, s));
  if (!store) return;
  const groupId = store.startsWith(team) ? "group-id1" : "group-id";
  const group = "/groups/{" + groupId + "}";
  const set = "/sets/{set-id}";
  const parent = set + "/parentGroup";
  const rest = path.slice(store.length);
  if (below(rest, group + set)) return { via: "group", path: store + rest.slice(group.length), remove: groupId,
    type: "group", requirement: "Verify parentGroup.id of this set in the same store. A site group is not a term group." };
  if (below(rest, parent + "/sets/{set-id1}")) return { via: "parentGroup",
    path: store + rest.slice(parent.length).replace("{set-id1}", "{set-id}"), remove: "set-id", type: "set",
    rename: ["set-id1", "set-id"], requirement: "Bind the second set, and verify both sets belong to the same parent group and store." };
  const child = set + "/children/{term-id}";
  const term = set + "/terms/{term-id}";
  if (below(rest, child)) return { via: "setChild", path: store + term + rest.slice(child.length), remove: "", type: "term",
    requirement: "Prove top-level membership in this set. A term ID alone does not establish hierarchy or pin context." };
  const nested = term + "/children/{term-id1}";
  if (below(rest, nested)) return { via: "termChild", path: store + term + rest.slice(nested.length), remove: "term-id",
    type: "term", rename: ["term-id1", "term-id"],
    requirement: "Bind the child ID. Verify this exact parent edge and rule out changed pin or reuse context in the selected set." };
}

function digest(value: string | Buffer) {
  return createHash("sha256").update(value).digest("hex");
}

function fingerprint(value: unknown) {
  return digest(JSON.stringify(value, (_, item) => item && typeof item === "object" && !Array.isArray(item)
    ? Object.fromEntries(Object.keys(item).sort().map(key => [key, item[key]])) : item));
}

function wire(path: Path, edge?: Pick<Relation, "remove" | "rename" | "type">) {
  const get = path.get;
  assert(get && !get.requestBody && get.responses?.["2XX"], "expected a body-free typed GET");
  const params = path.parameters ?? [];
  if (edge?.remove) {
    const removed = params.filter(p => p.name === edge.remove);
    assert(removed.length === 1 && removed[0]?.in === "path" && removed[0].required === true &&
      removed[0]["x-ms-docs-key-type"] === edge.type, "different parent key");
    if (edge.rename) assert(params.some(p => p.name === edge.rename?.[0] && p["x-ms-docs-key-type"] === edge.type &&
      p.in === "path" && p.required === true), "different nested key");
  }
  const keys = params.filter(p => !edge?.remove || p.name !== edge.remove).map(p =>
    edge?.rename && p.name === edge.rename[0] ? { ...p, name: edge.rename[1] } : p);
  return {
    keys: fingerprint(keys), fieldsAndQuery: fingerprint(get.parameters ?? []), responses: fingerprint(get.responses),
    paging: fingerprint(get["x-ms-pageable"] ?? null), security: fingerprint(get.security ?? null),
    lifecycle: fingerprint([get.deprecated, Reflect.get(get, "x-ms-deprecation")]),
  };
}

// These digests cover the complete same-version query declarations, response
// references and paging rules. They say nothing about delegated permission,
// chosen projection or the authority that produced a concrete reference.
export function compareNavigation(version: Version, path: string, paths: Record<string, Path>) {
  const edge = navigationEdge(version, path);
  const nested = paths[path];
  const direct = edge && paths[edge.path];
  if (!edge || !nested?.get || !direct?.get) return;
  const a = wire(nested, edge);
  const b = wire(direct);
  const differences = (Object.keys(a) as (keyof typeof a)[]).filter(key => a[key] !== b[key]);
  return { ...edge, counterpart: version + ":" + direct.get.operationId, differences,
    wire: fingerprint(a), counterpartWire: fingerprint(b) };
}

// Structural comparison for a task on an independently verified group root.
// The M365 group and taxonomy group occupy different slots. This comparison
// never turns the nested URL into an authenticated Graph route.
export function compareMemberSite(path: string, paths: Record<string, Path>) {
  if (!below(path, team + "/termStore")) return;
  const route = path.slice("/groups/{group-id}".length).replace("{group-id1}", "{group-id}");
  const from = paths[path], to = paths[route];
  if (!from?.get || !to?.get || from.get.deprecated || to.get.deprecated ||
      from.get.operationId !== "groups." + to.get.operationId || !to.get.operationId.startsWith("sites.")) return;
  const owner = from.parameters?.[0], siteKey = from.parameters?.[1];
  if (owner?.name !== "group-id" || owner.schema?.type !== "string" || siteKey?.name !== "site-id" ||
      siteKey.schema?.type !== "string" || siteKey["x-ms-docs-key-type"] !== "site" ||
      siteKey.in !== "path" || !siteKey.required) return;
  const remove = "group-id";
  const rename = path.includes("{group-id1}") ? ["group-id1", "group-id"] as [string, string] : undefined;
  const a = wire(from, { remove, type: "group", rename });
  const b = wire(to);
  if (fingerprint(a) !== fingerprint(b)) return;
  return { route, wire: fingerprint(a), remove, rename,
    reciprocal: !!(from["x-ms-docs-grouped-path"]?.includes(route) && to["x-ms-docs-grouped-path"]?.includes(path)) };
}

// Compare a selected set’s parent collection with the sets under a
// verified group. The two keys are deliberately different. The set request
// must supply the group identity before the collection can be selected.
export function compareParentSets(path: string, paths: Record<string, Path>) {
  const suffix = "/sets/{set-id}/parentGroup/sets";
  if (!path.endsWith(suffix)) return;
  const store = path.slice(0, -suffix.length);
  if (store !== "/termStore" && store !== site + "/termStore") return;
  const direct = store + "/groups/{group-id}/sets";
  const from = paths[path], to = paths[direct];
  if (!from?.get || !to?.get || from.get.deprecated || to.get.deprecated ||
      from.get.operationId !== to.get.operationId.replace(".groups.ListSets", ".sets.parentGroup.ListSets")) return;
  const a = wire(from, { remove: "set-id", type: "set" });
  const b = wire(to, { remove: "group-id", type: "group" });
  if (fingerprint(a) !== fingerprint(b)) return;
  return { direct, wire: fingerprint(a) };
}

export function contractDifferences(a: Transport, b: Transport) {
  const fields = ["id", "version", "path", "operationId", "documentation", "method", "scope", "target", "authority", "effect", "projection", "paging", "preconditions"] as const;
  const differences: string[] = fields.filter(key => a[key] !== b[key]);
  const left = JSON.parse(a.preconditions);
  const right = JSON.parse(b.preconditions);
  if (fingerprint([left.consumes, left.produces]) !== fingerprint([right.consumes, right.produces])) differences.push("producer");
  return differences;
}

// Pinned CSDL relationships: workbook and workbookWorksheet both contain
// Collection(graph.workbookTable). termStore.store and termStore.group contain
// sets. set.children, set.terms and term.children all return terms. Identity
// and parent semantics are supplied separately by the resource definitions.
const csdl = {
  "v1.0": "7f94057ea0cb22b7ae53b88ee798f5484bd7bccd2796fa2338e7899f30dbfc03",
  beta: "14351c34077a87514b26f286748bede812711875e53fb88dd0755a3079dcf82c",
};
const facts = {
  workbook: ["collection of tables associated with the workbook"],
  workbookworksheet: ["tables that are part of the worksheet"],
  workbooktable: ["unique identifier for the table in the workbook", "worksheet containing the current table"],
  "termstore-store": ["Collection of all sets available in the term store"],
  group: ["The list of SharePoint sites in this group. Access the default site with /sites/root."],
  site: ["/groups/{group-id}/sites/root", "termStore under this site.", "sharepointIds"],
  "termstore-group": ["All sets under the group", "ID of the parent site of this group.", "`global`, `system`, and `siteCollection`"],
  "termstore-set": ["Unique identifier.", "parent [group] that contains the set", "Children terms of set", "All the terms under the set"],
  "termstore-term": ["Unique identifier of term", "Children of current term", "in which the term is created"],
  "termstore-relation": ["a term can be pinned under a different term in a different term set", "in which the relation is relevant"],
};
const metadata = "3b4f454d217534ce29fe01d4132dd17a3ce3f415";
const docs = "bb9ba2fd2eb76d168b667f522aeda0d3c22fadc1";
// CSDL overloads bound to a workbookRange. A worksheet's cell and usedRange
// operations have different receivers even when their argument lists match.
const signatures = new Map<string, { method: string; fields: [string, string][] }>();
function overload(method: string, names: string[], type = "Int32") {
  const fields = names.map((n): [string, string] => [n, type]);
  const args = names.map(n => n + "=" + (type === "String" ? "'{" + n + "}'" : "{" + n + "}"));
  signatures.set(method + "(" + args.join(",") + ")", { method, fields });
}
for (const method of ["columnsAfter", "columnsBefore", "rowsAbove", "rowsBelow"]) {
  overload(method, []);
  overload(method, ["count"]);
}
for (const method of ["entireColumn", "entireRow", "lastCell", "lastColumn", "lastRow", "usedRange", "visibleView"]) overload(method, []);
for (const method of ["boundingRect", "intersection"]) overload(method, ["anotherRange"], "String");
overload("cell", ["row", "column"]);
overload("row", ["row"]);
overload("column", ["column"]);
overload("offsetRange", ["rowOffset", "columnOffset"]);
overload("resizedRange", ["deltaRows", "deltaColumns"]);
overload("usedRange", ["valuesOnly"], "Boolean");

function rangeResult(get: Get, type: string) {
  const response = get.responses["2XX"] as { content?: { "application/json"?: { schema?: unknown } } };
  const schema = response?.content?.["application/json"]?.schema;
  return !!schema && fingerprint(schema) === fingerprint({ anyOf: [
    { $ref: "#/components/schemas/microsoft.graph." + type }, { type: "object", nullable: true },
  ] });
}

export function rangeMember(path: string, paths: Record<string, Path>) {
  if (!below(path, workbook)) return;
  const receiver = path.slice(0, path.lastIndexOf("/"));
  const parent = paths[receiver]?.get;
  const row = paths[path];
  if (!row?.get || !parent || !rangeResult(parent, "workbookRange")) return;
  const segment = path.slice(receiver.length + 1);
  // The two ordinal placeholders avoid colliding with the preceding cell.
  const cell = receiver.endsWith("/cell(row={row},column={column})");
  const member = cell && (segment === "row(row={row1})" || segment === "column(column={column1})")
    ? segment.replace("1}", "}") : segment;
  const spec = signatures.get(member);
  if (!spec) return;
  const result = spec.method === "visibleView" ? "workbookRangeView" : "workbookRange";
  assert(rangeResult(row.get, result) && !row.get.requestBody && !row.get["x-ms-pageable"], "unexpected range result");
  const slots = spec.fields.map(([name, type]) => {
    const slot = member === segment ? name : name + "1";
    const matches = row.parameters?.filter(p => p.name === slot);
    const key = matches?.[0];
    const schema = key?.schema;
    assert(matches?.length === 1 && key?.in === "path" && key.required && schema &&
      (type === "Int32" ? schema.type === "number" && schema.format === "int32" : schema.type === type.toLowerCase()),
    "different range overload");
    return { name, slot, type };
  });
  return { receiver, member, slots, result };
}

// Check literal declarations only inside the immutable, digest-verified CSDL.
// This is not an XML parser for arbitrary documents.
function modelFacts(xml: string) {
  const graph = xml.split('<Schema Namespace="microsoft.graph" Alias="graph"')[1]?.split("</Schema>")[0];
  const store = xml.split('<Schema Namespace="microsoft.graph.termStore"')[1]?.split("</Schema>")[0];
  assert(graph && store);
  for (const [type, property, target] of [
    ["workbook", "tables", "Collection(graph.workbookTable)"],
    ["workbookWorksheet", "tables", "Collection(graph.workbookTable)"],
    ["workbookTable", "worksheet", "graph.workbookWorksheet"],
    ["store", "groups", "Collection(microsoft.graph.termStore.group)"],
    ["set", "relations", "Collection(microsoft.graph.termStore.relation)"],
    ["term", "relations", "Collection(microsoft.graph.termStore.relation)"],
    ["store", "sets", "Collection(microsoft.graph.termStore.set)"],
    ["group", "sets", "Collection(microsoft.graph.termStore.set)"],
    ["set", "parentGroup", "microsoft.graph.termStore.group"],
    ["set", "terms", "Collection(microsoft.graph.termStore.term)"],
    ["set", "children", "Collection(microsoft.graph.termStore.term)"],
    ["term", "children", "Collection(microsoft.graph.termStore.term)"],
  ] as const) {
    const section: string = type.startsWith("workbook") ? graph : store;
    const entity: string | undefined = section.split('<EntityType Name="' + type + '" BaseType="graph.entity">')[1]?.split("</EntityType>")[0];
    assert(entity?.includes('<NavigationProperty Name="' + property + '" Type="' + target + '" ContainsTarget="true"'),
      "review CSDL navigation " + type + "." + property);
  }
  for (const { method, fields } of signatures.values()) {
    const functions = graph.split('<Function Name="' + method + '" IsBound="true" IsComposable="true">').slice(1);
    const result = method === "visibleView" ? "workbookRangeView" : "workbookRange";
    const matches = functions.filter(text => {
      const lines = text.split("</Function>")[0]?.trim().split("\n").map(l => l.trim()) ?? [];
      return lines.length === fields.length + 2 && lines[0]?.includes('Type="graph.workbookRange"') &&
        fields.every(([name, type], i) => lines[i + 1]?.startsWith('<Parameter Name="' + name + '" Type="Edm.' + type + '"')) &&
        lines.at(-1)?.startsWith('<ReturnType Type="graph.' + result + '"');
    });
    assert.equal(matches.length, 1, "review range method " + method);
  }
}

export function navigationInputs(dir: string, version: Version) {
  const lock = JSON.parse(readFileSync(join(import.meta.dirname, "../../packages/graph/openapi.lock"), "utf8"));
  const yaml = readFileSync(join(dir, version + ".yaml"));
  const model = readFileSync(join(dir, version + "-Prod.csdl"));
  assert(lock.metadata.commit === metadata && digest(yaml) === lock.metadata[version].sha256 &&
    digest(model) === csdl[version], "review metadata and CSDL together");
  const xml = model.toString();
  modelFacts(xml);
  const groupBody = xml.split('<EntityType Name="group" BaseType="graph.directoryObject"')[1]?.split("</EntityType>")[0];
  assert(groupBody?.includes('<NavigationProperty Name="sites" Type="Collection(graph.site)" ContainsTarget="true" />'));
  const siteBody = xml.split('<EntityType Name="site" BaseType="graph.baseItem">')[1]?.split("</EntityType>")[0];
  assert(siteBody?.includes('<NavigationProperty Name="termStore" Type="microsoft.graph.termStore.store" ContainsTarget="true" />'));
  if (version === "beta") assert(xml.includes('<Singleton Name="termStore" Type="microsoft.graph.termStore.store" />'));
  const terms = xml.split('<Schema Namespace="microsoft.graph.termStore"')[1]?.split("</Schema>")[0];
  const termGroup = terms?.split('<EntityType Name="group" BaseType="graph.entity">')[1]?.split("</EntityType>")[0];
  assert(termGroup?.includes('<Property Name="parentSiteId" Type="Edm.String" />') &&
    termGroup.includes('<Property Name="scope" Type="microsoft.graph.termStore.termGroupScope" />'));
  for (const [source, key, type] of [["relation", "fromTerm", "term"], ["relation", "toTerm", "term"],
    ["relation", "set", "set"], ["term", "set", "set"]]) {
    const entry = terms?.split('<EntityType Name="' + source + '" BaseType="graph.entity">')[1]?.split("</EntityType>")[0];
    assert(entry?.includes('<NavigationProperty Name="' + key + '" Type="microsoft.graph.termStore.' + type + '" />'));
  }
  const archive = join(dir, "docs.tar.gz");
  assert(lock.docs.commit === docs && digest(readFileSync(archive)) === lock.docs.sha256, "review navigation documentation");
  const prefix = "microsoft-graph-docs-contrib-" + docs + "/api-reference/" + version + "/resources/";
  const out = mkdtempSync(join(tmpdir(), "navigation-"));
  try {
    execFileSync("tar", ["-xzf", archive, "-C", out, ...Object.keys(facts).map(k => prefix + k + ".md")]);
    for (const [resource, statements] of Object.entries(facts)) {
      const page = readFileSync(join(out, prefix + resource + ".md"), "utf8");
      if (resource === "site" && version === "v1.0") assert(page.includes("The default termStore under this site."));
      for (const fact of statements) assert(page.includes(fact), "review " + resource + " evidence: " + fact);
    }
  } finally {
    rmSync(out, { recursive: true, force: true });
  }
  return (load(yaml.toString(), { schema: JSON_SCHEMA }) as { paths: Record<string, Path> }).paths;
}

// This index can explain what a registered counterpart already checks. It
// never copies a grant to a pending source or uses a beta alternate for calls.
export function counterpartEvidence(id: string, read: Transport, route: string, version: Version) {
  assert(read.id === id && read.authority === id && read.path === route &&
    read.method === "GET" && read.effect === "read", "unexpected navigation counterpart");
  const p = JSON.parse(read.preconditions);
  return { authority: read.authority, target: read.target, scope: read.scope, effect: read.effect,
    version: read.version, sameVersion: version === read.version, paging: read.paging,
    fields: Object.keys(JSON.parse(read.projection)), projection: fingerprint(read.projection),
    preconditions: fingerprint(read.preconditions), consumes: p.consumes, produces: p.produces,
    matches: p.matchArgs, missing: "The pending selector has no independently authorized transport." };
}

// A single current authority actually verifies the group removed from the
// template. The extra selector using a second set ID still cannot use this
// witness. This is evidence about the selected target, not the nested URL.
export function groupSetWitness(sourceId: string, read: Transport) {
  if (sourceId !== "v1.0:sites.termStore.groups.GetSets" || read.id !== "sharepoint.taxonomy.set") return;
  assert(read.authority === read.id && read.version === "v1.0" && read.target === "sites" && read.method === "GET" &&
    read.path === site + "/termStore/sets/{set-id}" && read.operationId === "sites.termStore.GetSets" &&
    read.documentation === "termstore-set-get" && read.scope === "TermStore.Read.All" && read.effect === "read" &&
    read.paging === "single", "review site term set target");
  const p = JSON.parse(read.preconditions);
  assert(p.termSet === true && p.expandParent === "parentGroup");
  assert.deepEqual(p.matchArgs, { "parentGroup.id": "groupId" });
  assert.deepEqual(p.ids, { "site-id": "siteId", "set-id": "setId" });
  assert.deepEqual(p.consumes.groupId, { kind: "sharepoint.taxonomy.groups", from: ["sharepoint.taxonomy.groups"], parents: ["siteId"] });
  assert.deepEqual(p.consumes.setId, { kind: "sharepoint.taxonomy.sets", from: ["sharepoint.taxonomy.sets"], parents: ["siteId", "groupId"] });
  assert.deepEqual(p.consumes.siteId, { kind: "sharepoint.site", from: ["sharepoint.sites.followed", "sharepoint.sites.root", "sharepoint.sites.get"] });
  assert.deepEqual(Object.keys(JSON.parse(read.projection)).sort(), ["createdDateTime", "id", "localizedNames"]);
  return { binding: { "site-id": "siteId", "group-id": "groupId", "set-id": "setId" },
    verifies: "parentGroup.id", missing: "No independent scope and wire contract for the nested group URL." };
}

async function audit(dir: string, file: string) {
  const { evidenceReads } = await import("../../packages/graph/src/registry.ts");
  const { trustedReads } = await import("./resolution.ts");
  const reads = new Map(trustedReads(evidenceReads).map(t => [t.id, t]));
  const snapshot = JSON.parse(readFileSync(file, "utf8"));
  assert(snapshot.metadata === metadata && snapshot.docs === docs && snapshot.decisions.length === 27_246 &&
    snapshot.digest === "901aefaa71ac765b6c8dba8302ccc931ef6ecf46ad7493e7733483db32d3c424", "different source inventory");
  const decisions = new Map<string, Decision>(snapshot.decisions.map((d: Decision) => [d.sourceId, d]));
  assert.equal(decisions.size, snapshot.decisions.length);
  for (const version of ["v1.0", "beta"] as const) {
    const paths = navigationInputs(dir, version);
    for (const [path, item] of Object.entries(paths)) {
      if (!item.get || path.endsWith("/$count")) continue;
      const area = below(path, workbook) ? "Excel" :
        path.split("/").some(part => part === "termStore" || part === "termStores") ? "SharePoint" : undefined;
      if (!area) continue;
      const sourceId = version + ":" + item.get.operationId;
      if (decisions.get(sourceId)?.kind !== "pending") continue;
      const comparison = compareNavigation(version, path, paths);
      const other = comparison && decisions.get(comparison.counterpart);
      const read = other?.transportId && reads.get(other.transportId);
      const range = rangeMember(path, paths);
      const witness = read && comparison && !comparison.differences.length ? groupSetWitness(sourceId, read) : undefined;
      const classification = witness ? "selected read verifies parent group" : comparison ? (comparison.differences.length ? "different declarations" : "parent binding required") :
        range ? "same method on a specific range" : "preserve selector";
      console.log(JSON.stringify({ sourceId, area, path, status: "pending", classification, witness, comparison, range,
        counterpartStatus: other?.kind, counterpartTransport: other?.transportId,
        contract: comparison && read ? counterpartEvidence(other.transportId!, read, comparison.path, version) : undefined }));
    }
  }
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  const [, , dir, file] = process.argv;
  assert(dir && file, "navigation.ts requires the public metadata directory and --resolutions JSON file");
  await audit(dir, file);
}
