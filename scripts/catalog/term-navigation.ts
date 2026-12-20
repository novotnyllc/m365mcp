// Offline user-task evidence. A shorter path can present the same metadata
// without establishing delegated support for the original navigation URL.
// Never import this report into release selection or resolveSources.
import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import { URL, pathToFileURL } from "node:url";
import { compareMemberSite, compareNavigation, compareParentSets, navigationInputs } from "./navigation.ts";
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
  const parentSets = compareParentSets(path, paths);
  const boundary = blocker(version, parentSets ? path.slice(0, -"/sets".length) : path) ?? chain.blocked;
  const steps = chain.steps;
  if (boundary || !chain.current) return { steps, blocked: boundary ?? "no proven canonical edge" };
  const scoped = root(path, site);
  const prefix = scoped ? "sharepoint.taxonomy." : "sharepoint.terms.";
  const parentPath = (scoped ? site : general) + "/sets/{set-id}/parentGroup";
  const parent = chain.current === parentPath || !!parentSets;
  const original = paths[path]?.get;
  if (!original || original.requestBody || original.deprecated || !original.responses["2XX"]) {
    return { steps, blocked: "missing body-free current GET" };
  }
  if (parent) {
    const current = paths[parentPath]?.get;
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
  const read = parentSets ? reads.get(prefix + "sets") : parent ? reads.get(prefix + "group") : branch ? reads.get(prefix + nested) :
    [...reads.values()].find(t => t.path === chain.current && t.version === version &&
      !["branch", "descendant", "branchRelations"].includes(t.id.slice(prefix.length)));
  if (!read || !read.id.startsWith(prefix)) return { steps, blocked: "no selected same-version counterpart" };
  if (parentSets && (read.path !== parentSets.direct || paths[read.path]?.get?.operationId !== read.operationId)) return { steps, blocked: "unknown group set collection" };
  if (branch && read.path !== chain.current) return { steps, blocked: "no exact child counterpart" };
  const actions = ["groups", "sets", "set"];
  if (branch || ["term", "termRelations", "children"].includes(read.id.slice(prefix.length))) actions.push("terms");
  if (via.has("termChild")) actions.push(branch ? "branch" : "children");
  const required = [...new Set([...actions.map(action => prefix + action), read.id])];
  if (parentSets) required.push(prefix + "group", prefix + "sets");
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
    ...(parentSets && { parentSets }),
    location: scoped ? "same verified site" : "same named global group",
    ...(via.has("parentGroup") && { sibling: "Check both sets against the same group. Use the second set reference." }),
    ...(via.has("setChild") && { top: "Select only a term actually listed at the top of this set." }),
    ...(via.has("termChild") && { nested: "Select the child from the given parent's listing. No inference of creation set or pin context." }) };
}

// A second, independent witness requires named siteCollection ownership.
// It applies to the selected group root only, never to another group site,
// an arbitrary group or site ID, an explicit store, or a relation endpoint.
export function localVocabularyTask(version: Version, path: string, paths: Paths, reads: ReadonlyMap<string, Transport>) {
  if (version !== "v1.0") return;
  const member = path.startsWith("/groups/") ? compareMemberSite(path, paths) : undefined;
  const direct = member?.route ?? path;
  if (!root(direct, site) || direct.includes("/relations/{") || direct.endsWith("/$count") ||
      direct.endsWith("/set") || direct.endsWith("/terms")) return;
  const prefix = member ? "sharepoint.groupSite." : "sharepoint.localTerms.";
  const request = paths[direct]?.get;
  if (!request || request.deprecated || request.requestBody || !request.responses?.["2XX"]) return;
  const exact = [...reads.values()].find(t => t.id.startsWith(prefix) && t.path === direct);
  const witness = exact ? undefined : termTask(version, direct, paths, reads);
  const summary = witness && "task" in witness ? witness : undefined;
  if (!exact && !summary?.task) return;
  const parent = !!summary?.parent;
  const action = (exact?.id ?? summary?.task)?.split(".").at(-1);
  const name = action === "descendant" ? "term" : action === "branchRelations" ? "termRelations" : action;
  if (!name) return;
  const actual = reads.get(prefix + name);
  if (!actual || paths[actual.path]?.get?.operationId !== actual.operationId) return;
  const nested = summary?.steps.some(s => s.via === "termChild");
  const chain = ["groups", "group", "sets", "set", "terms"];
  const index = chain.indexOf(name);
  const actions = name === "languages" ? [] : parent || name === "relations" ? chain.slice(0, 4) :
    index >= 0 ? chain.slice(0, index) : chain.slice();
  if (nested) actions.push("children");
  actions.push(name);
  if (summary?.parentSets) actions.splice(-1, 0, "group");
  const owner = member ? ["mail.groups.memberships", prefix + "root"] : ["sharepoint.sites.followed", "sharepoint.sites.get"];
  const rights = [...owner, ...actions.map(s => prefix + s)].map(id => {
    const t = reads.get(id);
    assert(t && t.id === t.authority && t.version === version && t.method === "GET" && t.effect === "read",
      "missing protected site vocabulary authority");
    const p = JSON.parse(t.preconditions);
    if (id === "mail.groups.memberships") {
      assert(t.scope === "GroupMember.Read.All" && t.path === "/me/memberOf" && p.produces.kind === "mail.group" && p.groupMail);
    } else if (id === "sharepoint.sites.followed") {
      assert(t.scope === "Sites.Read.All" && p.tenantSite && t.path === "/me/followedSites");
    } else if (owner.includes(id)) {
      assert(t.scope === "Sites.Read.All" && p.tenantSite && t.path === (member ? "/groups/{group-id}/sites/root" : "/sites/{site-id}"));
      if (member) assert(p.consumes.ownerId.kind === "mail.group" && p.vocabulary.membership[0].authority === owner[0]);
    } else {
      const v = p.vocabulary;
      assert(t.scope === "TermStore.Read.All" && t.target === "sites" && root(t.path, site) && p.ids["site-id"] === "siteId" &&
        v.beforeAndAfter && v.owned === !!member && v.context.authority === owner.at(-1) &&
        p.consumes.siteId.from.length === 1 && p.consumes.siteId.from[0] === owner.at(-1));
      if (member) assert(p.consumes.ownerId.kind === "mail.group" && p.consumes.siteId.parents.join() === "ownerId");
      if (v.action !== "languages") assert(v.local.scope === "siteCollection" && v.local.match === "parentSiteId");
      if (v.action === "groups") assert(p.filter.field === "displayName" && p.filter.op === "eq" && v.select === "parentSiteId");
      if (v.action === "set") assert(p.termSet && p.matchArgs["parentGroup.id"] === "groupId" &&
        v.expand === "parentGroup($select=id,scope,parentSiteId)");
      if (p.consumes.setId && v.action !== "set") assert(v.verify.authority === prefix + "set" &&
        p.consumes.setId.parents.includes("groupId"));
      if (p.consumes.termId) assert(p.consumes.termId.parents.includes("setId") && p.consumes.termId.parents.includes("groupId"));
    }
    return { id, source: t.operationId.startsWith("v1.0:") ? t.operationId : version + ":" + t.operationId,
      page: version + ":api/" + t.documentation + ".md", scope: t.scope, target: t.target, effect: t.effect,
      paging: t.paging, projection: JSON.parse(t.projection), bindings: p };
  });
  return { task: actual.id, rights, member, steps: summary?.steps ?? [],
    guard: name === "languages" ? "Recheck the same verified site and return only its default language." :
      "Named siteCollection group with exact parentSiteId. Every GET checks the selected site before and after.",
    ...(summary?.parentSets && { parentSets: summary.parentSets }),
    ...(member && { owner: "The selected site must be the verified root of this directly joined Microsoft 365 group." }),
    ...(summary?.parent && { parent: summary.parent }), ...(summary?.sibling && { sibling: summary.sibling }),
    ...(summary?.nested && { nested: summary.nested }), ...(summary?.top && { top: summary.top }) };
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
    "183f6556df4ba80727871d08d50ea5c8247ad3c96fd16f37fec233bc65a32e9d", "review the exact taxonomy authorities");
  const reads = new Map(contracts.map(t => [t.id, t]));
  const all = trustedReads(evidenceReads);
  const registry = new Map(all.map(t => [t.id, t]));
  const local = all.filter(t => /^sharepoint\.(groupSite|localTerms)\./.test(t.id));
  assert.equal(local.length, 23);
  for (const t of [...local, registry.get("mail.groups.memberships")!, registry.get("sharepoint.sites.followed")!, registry.get("sharepoint.sites.get")!]) {
    const d = decisions.get(t.operationId.startsWith("v1.0:") ? t.operationId : t.version + ":" + t.operationId);
    assert(d && (d.kind === "selected" || d.kind === "omission") && (d.transportId === t.id || d.siblings?.includes(t.id)),
      "missing verified site vocabulary route " + t.id);
  }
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
      const localSelection = localVocabularyTask(version, path, paths, registry);
      console.log(JSON.stringify({ sourceId, version, path, wireStatus: "pending", ...task, localSelection }));
    }
  }
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  const [, , dir, file] = process.argv;
  assert(dir && file, "term-navigation.ts requires the pinned metadata directory and --resolutions JSON");
  await report(dir, file);
}
