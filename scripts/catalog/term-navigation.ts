// Offline user-task evidence. A shorter path can present the same metadata
// without establishing delegated support for the original navigation URL.
// Never import this report into release selection or resolveSources.
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { URL, pathToFileURL } from "node:url";
import { compareNavigation, navigationInputs } from "./navigation.ts";
import type { Transport } from "./resolution.ts";

type Version = "beta" | "v1.0";
type Paths = ReturnType<typeof navigationInputs>;
type Decision = { sourceId: string; kind: string; transportId?: string; siblings?: string[] };
const general = "/termStore";
const site = "/sites/{site-id}/termStore";
const root = (path: string, selector: string) => path === selector || path.startsWith(selector + "/");

export function termChain(version: Version, path: string, paths: Paths) {
  const steps = [];
  let current = path;
  for (let depth = 0; depth < 4; depth++) {
    const edge = compareNavigation(version, current, paths);
    if (!edge || edge.via === "worksheet") break;
    const reciprocal = paths[current]?.["x-ms-docs-grouped-path"]?.includes(edge.path) &&
      paths[edge.path]?.["x-ms-docs-grouped-path"]?.includes(current);
    if (edge.differences.length) return { steps, blocked: "different query, keys, lifecycle, response, security or paging" };
    // The generator groups some singletons separately. Preserve that fact.
    // They can contribute only a task witness from a validated listing.
    steps.push({ ...edge, reciprocal: !!reciprocal });
    current = edge.path;
  }
  return { steps, current };
}

function blocker(version: Version, path: string) {
  if (path.endsWith("/$count")) return "count has independent paging and permission semantics";
  if (path.includes("/getByPath(")) return "unverified path-selected site";
  if (path.startsWith("/groups/")) return "M365 group and site selectors require their own proof";
  if (path.includes("/termStores")) return "explicit store selector differs from default store";
  if (root(path, site) && version === "beta") return "no same-version site traversal chain";
  if (!root(path, site) && !(version === "beta" && root(path, general))) return "different store selector";
  if (path.includes("/relations/{")) return "pin and reuse endpoints can cross sets and have no sealed relation issuer";
  if (path.endsWith("/set")) return "the creation set can differ from the selected set";
  if (path.endsWith("/terms") || path.endsWith("/sets")) return "whole collections differ from immediate children or a single set";
  return;
}

export function termTask(version: Version, path: string, paths: Paths, reads: ReadonlyMap<string, Transport>) {
  const chain = termChain(version, path, paths);
  const boundary = blocker(version, path) ?? chain.blocked;
  const steps = chain.steps;
  if (boundary || !chain.current) return { steps, blocked: boundary ?? "no proven canonical edge" };
  const scoped = root(path, site);
  const prefix = scoped ? "sharepoint.taxonomy." : "sharepoint.terms.";
  const parent = chain.current === (scoped ? site : general) + "/sets/{set-id}/parentGroup";
  const original = paths[path]?.get;
  if (!original || original.requestBody || original.deprecated || !original.responses["2XX"]) {
    return { steps, blocked: "missing body-free current GET" };
  }
  if (parent) {
    const current = paths[chain.current]?.get;
    const reply = current?.responses["2XX"] as {content?: {"application/json"?: {schema?: {$ref?: string}}}} | undefined;
    if (current?.operationId !== (scoped ? "sites." : "") + "termStore.sets.GetParentGroup" ||
        current.parameters?.map(p => p.name).join(",") !== "$select,$expand" || current["x-ms-pageable"] ||
        reply?.content?.["application/json"]?.schema?.$ref !== "#/components/schemas/microsoft.graph.termStore.group") {
      return { steps, blocked: "different parent group model" };
    }
  }
  if (!steps.length && !parent) return { steps, blocked: "no proven canonical edge" };
  if (steps.some(s => !s.reciprocal) && !/\/(?:sets|terms)\/\{(?:set|term)-id\}$/.test(chain.current)) {
    return { steps, blocked: "missing reciprocal OAS grouping" };
  }
  const via = new Set(steps.map(step => step.via));
  const branch = scoped && via.has("termChild");
  const nested = chain.current.endsWith("/relations") ? "branchRelations" : "descendant";
  const read = parent ? reads.get(prefix + "group") : branch ? reads.get(prefix + nested) :
    [...reads.values()].find(t => t.path === chain.current && t.version === version &&
      !["branch", "descendant", "branchRelations"].includes(t.id.slice(prefix.length)));
  if (!read || !read.id.startsWith(prefix)) return { steps, blocked: "no selected same-version counterpart" };
  if (branch && read.path !== chain.current) return { steps, blocked: "no exact child counterpart" };
  const actions = ["groups", "sets", "set"];
  if (branch || ["term", "termRelations", "children"].includes(read.id.slice(prefix.length))) actions.push("terms");
  if (via.has("termChild")) actions.push(branch ? "branch" : "children");
  const required = [...new Set([...actions.map(action => prefix + action), read.id])];
  const rights = required.map(id => {
    const t = reads.get(id);
    assert(t && t.authority === id && t.version === version && t.method === "GET" && t.effect === "read" &&
      t.target === (scoped ? "sites" : "termStore") && t.scope === "TermStore.Read.All", "unverified taxonomy authority");
    const p = JSON.parse(t.preconditions);
    if (scoped) assert(p.consumes.siteId.kind === "sharepoint.site" && p.ids["site-id"] === "siteId");
    else assert(!p.consumes?.siteId && !p.ids?.["site-id"]);
    if (id === prefix + "groups" && !scoped) assert.deepEqual(p.filter, { field: "displayName", op: "eq", arg: "name" });
    if (id === prefix + "set") {
      assert(p.termSet && p.expandParent === "parentGroup" && p.matchArgs["parentGroup.id"] === "groupId");
      assert.deepEqual(p.consumes.setId.parents, scoped ? ["siteId", "groupId"] : ["groupId"]);
    }
    if (id === prefix + "terms" || id === prefix + "branch" || id === prefix + "children" && via.has("termChild")) {
      assert(p.produces?.kind === prefix + "terms" && p.consumes.setId.kind === prefix + "set");
    }
    return { id, source: version + ":" + t.operationId, page: version + ":api/" + t.documentation + ".md",
      target: t.target, scope: t.scope, effect: t.effect, projection: JSON.parse(t.projection), paging: t.paging, bindings: p };
  });
  // This is an ordered recipe for protected selections. The original request
  // cannot be redirected or satisfied using an untrusted caller-supplied ID.
  return { steps, task: read.id, rights,
    proof: parent ? "expanded parentGroup.id and separately selected group" :
      steps.every(s => s.reciprocal) ? "reciprocal OAS and protected selections" : "protected selection only",
    ...(parent && { parent: "Check parentGroup.id on the selected set, then read that exact protected group." }),
    location: scoped ? "same verified site" : "same named global group",
    ...(via.has("parentGroup") && { sibling: "Check both sets against the same group. Use the second set reference." }),
    ...(via.has("setChild") && { top: "Select only a term actually listed at the top of this set." }),
    ...(via.has("termChild") && { nested: "Select the child from the given parent's listing. No inference of creation set or pin context." }) };
}

async function report(dir: string, file: string) {
  const { evidenceReads } = await import("../../packages/graph/src/registry.ts");
  const { trustedReads } = await import("./resolution.ts");
  const snapshot = JSON.parse(readFileSync(file, "utf8"));
  const lock = JSON.parse(readFileSync(new URL("../../packages/graph/openapi.lock", import.meta.url), "utf8"));
  assert(snapshot.docs === lock.docs.commit && snapshot.metadata === lock.metadata.commit &&
    snapshot.digest === "901aefaa71ac765b6c8dba8302ccc931ef6ecf46ad7493e7733483db32d3c424");
  const decisions = new Map<string, Decision>(snapshot.decisions.map((d: Decision) => [d.sourceId, d]));
  assert.equal(decisions.size, 27246);
  const contracts = trustedReads(evidenceReads).filter(t => /^sharepoint\.(terms|taxonomy)\./.test(t.id))
    .sort((a, b) => a.id.localeCompare(b.id, "en"));
  assert.equal(createHash("sha256").update(JSON.stringify(contracts)).digest("hex"),
    "1b4309339ef46a2c3938c1f1c0ff90c0fd677989f00b7a425a287dc4912f1054", "review the exact taxonomy authorities");
  const reads = new Map(contracts.map(t => [t.id, t]));
  for (const version of ["v1.0", "beta"] as const) {
    const paths = navigationInputs(dir, version);
    for (const t of contracts.filter(t => t.version === version)) {
      const d = decisions.get(version + ":" + t.operationId);
      assert(d?.kind === "selected" && (d.transportId === t.id || d.siblings?.includes(t.id)) && paths[t.path]?.get?.operationId === t.operationId,
        "missing canonical read " + t.id);
    }
    for (const [path, item] of Object.entries(paths)) {
      if (!item.get || !/\/termStores?(?:\/|$)/.test(path)) continue;
      const sourceId = version + ":" + item.get.operationId;
      if (decisions.get(sourceId)?.kind !== "pending") continue;
      const task = termTask(version, path, paths, reads);
      console.log(JSON.stringify({ sourceId, version, path, wireStatus: "pending", ...task }));
    }
  }
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  const [, , dir, file] = process.argv;
  assert(dir && file, "term-navigation.ts requires the pinned metadata directory and --resolutions JSON");
  await report(dir, file);
}
