import { administration } from "./areas/cross-workload.metadata.ts";
import assert from "node:assert/strict";

export type Source = Readonly<{
  id: string; version: string; topic: string; subgroup: string; scopes: readonly string[];
} & ({
  kind: "operation"; method: string; path: string; operationId: string; documentation: readonly string[];
  grouped: readonly string[]; selector: string; unusual: boolean; body: boolean; parameters: readonly string[];
} | {
  kind: "documentation"; method: string | null; path: string | null; request: string; documentation: string;
})>;

// A family organizes review. Only exact transport selections can enter the allowlist.
export type Family = { task: string; target: string; effect: string } & (
  { status?: "review"; reason?: string } | { status: "excluded"; reason: string; evidence: string }
);
export type Rule = { id: string; classify: (row: Source) => Family | undefined };
export type Area = { topic: string; rules: readonly Rule[] };

function nonempty(value: unknown): value is string {
  return typeof value === "string" && !!value.trim();
}

function resolve(area: Area, source: Source) {
  if (area.topic !== source.topic) return;
  let match: { source: Source; family: Family; rule: string } | undefined;
  for (const rule of area.rules) {
    const family = rule.classify(source);
    if (family === undefined) continue;
    assert(!match, `conflicting rules for ${source.id}: ${match?.rule} and ${rule.id}`);
    assert([family.task, family.effect, family.target].every(nonempty), "incomplete family for " + source.id);
    assert(family.status === undefined || family.status === "review" || family.status === "excluded",
      "invalid family status for " + source.id);
    if (family.status === "excluded") {
      const pages = source.kind === "operation" ? source.documentation : [source.documentation];
      assert(nonempty(family.reason) && nonempty(family.evidence) &&
        (administration(source)?.evidence === family.evidence ||
          (!family.evidence.includes("/") && pages.includes(family.evidence)) ||
          /^https:\/\/learn\.microsoft\.com\/en-us\/graph\/[\w-][^\s\\]*$/.test(family.evidence)),
      "exclusion needs rationale and source evidence for " + source.id);
    }
    match = { source, family, rule: rule.id };
  }
  return match;
}

export function classify(area: Area, source: Source) {
  return resolve(area, source)?.family;
}

export function review(area: Area, rows: readonly Source[]) {
  const unused = new Set(area.rules.map(rule => rule.id));
  assert(nonempty(area.topic) && unused.size && unused.size === area.rules.length && [...unused].every(nonempty),
    "missing or duplicate rule in " + area.topic);
  const seen = new Set<string>();
  const decisions = [];
  for (const source of rows) {
    if (source.topic !== area.topic) continue;
    assert(!seen.has(source.id), "duplicate source " + source.id);
    seen.add(source.id);
    const match = resolve(area, source);
    assert(match, "unclassified source " + source.id);
    unused.delete(match.rule);
    decisions.push(match);
  }
  assert(!unused.size, "stale rules in " + area.topic + ": " + [...unused].join(", "));
  return decisions;
}

export type Evidence = {
  sources: Source[];
  pageScopes: Map<string, readonly string[]>;
  unsupported?: Set<string>;
  auxiliary?: Source[];
  functionNames?: Set<string>;
  models?: Map<string, import("./provenance-models.ts").Models>;
  apiRequests?: Map<string, ReadonlySet<string>>;
  groupSchemas?: Map<string, string>;
  resourcePages?: ReadonlyMap<string, string>;
  operationEvidence?: Map<string, { url?: string; retirement?: string; removalDate?: string; description?: string }>;
};

export function documentationSource(version: string, documentation: string, scopes: string[],
  { topic, subgroup, request }: { topic: string; subgroup: string; request: string }): Source {
  const route = /^([A-Z]+) (\/.*)$/.exec(request);
  return {
    id: version + ":api/" + documentation + ".md#" + request, kind: "documentation",
    version, documentation, topic, subgroup, request, scopes, method: route?.[1] ?? null, path: route?.[2] ?? null,
  };
}

export function families(areas: readonly Area[], sources: readonly Source[]) {
  const topics = [...new Set(sources.map(row => row.topic))].sort();
  assert.deepEqual(areas.map(area => area.topic).sort(), topics, "missing, duplicate or stale topic");
  const decisions = areas.flatMap(area => review(area, sources));
  const groups = Map.groupBy(decisions, ({ source, family }) => JSON.stringify([
    source.topic, family.task, family.target, family.effect, family.status ?? "review",
  ]));
  return Array.from(groups.values(), members => {
    const first = members[0];
    assert(first);
    const { task, target, effect, status = "review" } = first.family;
    return {
      topic: first.source.topic, task, target, effect, status,
      members: members.map(({ source, family, rule }) => ({
        source, rule, reason: family.reason, evidence: family.status === "excluded" ? family.evidence : undefined,
      })),
    };
  });
}
