import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import type { Evidence, families, Source } from "./families.ts";
import type { resolveSources } from "./resolution.ts";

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
