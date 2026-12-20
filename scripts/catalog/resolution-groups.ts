import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import type { Evidence, families, Source } from "./families.ts";
import type { ProjectionIndex } from "./provenance-projection.ts";
import type { resolveSources, Transport } from "./resolution.ts";

type Decision = ReturnType<typeof resolveSources>[number];

function priority(source: Source, auxiliary: Set<string>, evidence: Evidence) {
  if (auxiliary.has(source.id)) return "helper-only";
  if (!source.path || !source.method) return "unparsed";
  if (source.scopes.length) return source.kind === "operation" ? "scoped-operation" : "scoped-documentation";
  if (source.kind === "documentation" || source.documentation.length) return "permission-review";
  if (evidence.operationEvidence?.get(source.id)?.url) return "external-link";
  if (source.grouped.length) return "grouped-navigation";
  return "unlinked";
}

// Group work for inspection only. The digest binds the exact evidence, family
// and decision for each member. Neither counts nor a group digest grant access.
export function reviewGroups(groups: ReturnType<typeof families>, decisions: Decision[], evidence: Evidence) {
  const byId = new Map(decisions.map(d => [d.sourceId, d]));
  assert.equal(byId.size, decisions.length, "duplicate decision");
  const auxiliary = new Set(decisions.flatMap(d => d.preflights ?? []));
  const rows = groups.flatMap(({ topic, task, target, effect, members }) => members.map(({ source, rule }) => {
    const decision = byId.get(source.id);
    assert(decision && byId.delete(source.id), "missing decision or duplicate source " + source.id);
    const bucket = decision.kind === "pending" ? priority(source, auxiliary, evidence) : decision.kind;
    const key = { topic, rule, effect, method: source.method, bucket };
    const entry = JSON.stringify([source, task, target, decision, evidence.operationEvidence?.get(source.id)]);
    return { key, id: source.id, version: source.version, entry };
  }));
  assert(!byId.size, "unmatched decision");
  const grouped = Map.groupBy(rows, row => JSON.stringify(row.key));
  return Array.from(grouped.keys()).sort().map(k => {
    const members = grouped.get(k);
    assert(members?.[0]);
    const digest = createHash("sha256").update(JSON.stringify(members.map(m => m.entry).sort())).digest("hex");
    const stable = members.filter(m => m.version === "v1.0").length;
    return { ...members[0].key, digest, stable, beta: members.length - stable,
      sourceIds: members.map(m => m.id).sort() };
  });
}

// Compare unresolved requests directly with a registered authority. A match on
// wire declarations does not establish that nested resources or versions behave
// identically. Never promote a row or propagate another page's delegated scope.
export function comparisons(groups: ReturnType<typeof families>, decisions: Decision[], evidence: Evidence,
  transports: readonly Transport[], projections?: ProjectionIndex) {
  const byId = new Map(groups.flatMap(group => group.members.map(({ source }) => [source.id, { group, source }] as const)));
  const registry = new Map(transports.map(t => [t.id, t]));
  const byRoute = Map.groupBy(decisions.flatMap(d => {
    const binding = byId.get(d.sourceId);
    return d.kind === "pending" && binding?.source.path ? [binding] : [];
  }), ({ source }) => source.method + " " + source.path);
  return decisions.flatMap(d => {
    if ((d.kind !== "selected" && d.kind !== "omission") || !d.transportId) return [];
    const anchor = byId.get(d.sourceId);
    assert(anchor, "missing comparison anchor");
    const a = anchor.source;
    const paths = new Set([a.path, ...(a.kind === "operation" ? a.grouped : [])]);
    return [d.transportId, ...(d.siblings ?? [])].flatMap(id => {
      const t = registry.get(id);
      assert(t, "missing comparison authority");
      const { consumes, produces } = JSON.parse(t.preconditions);
      const producers = Object.values<{ from: string[] }>(consumes ?? {}).flatMap(ref => ref.from).sort();
      return Array.from(paths).flatMap(path => (byRoute.get(a.method + " " + path) ?? []).flatMap(({ group, source: b }) => {
        const exact = a.path === b.path;
        if (!exact && (a.version !== b.version || a.kind !== "operation" || b.kind !== "operation" ||
          !b.grouped.includes(a.path))) return [];
        const pages = b.kind === "operation" ? b.documentation : [b.documentation];
        const citing = pages.filter(slug => {
          const key = b.version + ":api/" + slug + ".md";
          const scopes = evidence.pageScopes.get(key + "#" + b.id) ?? evidence.pageScopes.get(key);
          return b.scopes.includes(t.scope) && scopes?.includes(t.scope);
        });
        const sameFamily = group === anchor.group;
        const aSchema = evidence.groupSchemas?.get(a.id);
        const bSchema = evidence.groupSchemas?.get(b.id);
        const declarations = !aSchema || !bSchema ? "unknown" : aSchema === bSchema ? "same" : "different";
        const sameParameters = a.kind === "operation" && b.kind === "operation"
          ? JSON.stringify(a.parameters.toSorted()) === JSON.stringify(b.parameters.toSorted()) : null;
        return [{ sourceId: b.id, anchorId: a.id, topic: b.topic, authority: t.authority,
          relation: !exact ? "navigation" : a.version !== b.version ? "version" : "page",
          sameFamily, sameKind: a.kind === b.kind, scope: t.scope, citing, declarations, sameParameters,
          samePage: citing.includes(t.documentation), paging: t.paging, effect: t.effect,
          projection: projections?.compare(a.id, b.id, id), producers, output: produces?.kind, helpers: d.preflights ?? [] }];
      }));
    });
  }).sort((a, b) => a.sourceId === b.sourceId ? (a.authority < b.authority ? -1 : 1) : a.sourceId < b.sourceId ? -1 : 1);
}
