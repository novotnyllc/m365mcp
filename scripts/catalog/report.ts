export type Row = {
  version: string; method: string; path: string; operationId: string;
  topic: string; subgroup: string; status: "allow" | "excluded" | "review";
  reason: string; grouped: string[]; scopes: string[]; selector: string; unusual: boolean;
};

// This report counts exact cross-version overlaps. It never merges different
// authorities, syntactic variants or operations with similar names.
export type Gap = { topic: string; subgroup: string; scopes: string[] };
export function report(rows: Row[], gaps: Gap[]) {
  const output = [];
  const operations = Object.groupBy(rows, row => row.topic);
  for (const topic of new Set([...Object.keys(operations), ...gaps.map(gap => gap.topic)])) {
    const group = operations[topic] ?? [];
    const omissions = gaps.filter(gap => gap.topic === topic);
    const pending = group.filter(r => r.status === "review");
    const stable = new Set(pending.filter(r => r.version === "v1.0").map(r => r.method + " " + r.path));
    const beta = pending.filter(r => r.version === "beta");
    // Only a direct upstream grouping inside the same selector and version is
    // review evidence. A shorter path is a filing order, never a route choice.
    const unique = pending.filter(r => r.version === "v1.0" || !stable.has(r.method + " " + r.path));
    const paths = new Set(unique.map(r => [r.version, r.selector, r.method, r.path].join(" ")));
    const navigationCandidates = unique.filter(r => r.grouped.some(path =>
      (path.length < r.path.length || (path.length === r.path.length && path < r.path)) &&
      paths.has([r.version, r.selector, r.method, path].join(" "))
    )).length;
    output.push({
      topic, pendingDocs: omissions.length,
      documentationScopes: [...new Set(omissions.flatMap(r => r.scopes))].sort(),
      documentationSubgroups: counts(omissions.map(r => r.subgroup)),
      allow: group.filter(r => r.status === "allow").length,
      excluded: group.filter(r => r.status === "excluded").length,
      review: pending.length, stable: stable.size, beta: beta.length,
      sameMethodPath: pending.length - unique.length,
      navigationCandidates, reviewFamilies: unique.length - navigationCandidates,
      unusual: pending.filter(r => r.unusual).length,
      withoutScopeEvidence: pending.filter(r => !r.scopes.length).length,
      scopes: [...new Set(pending.flatMap(r => r.scopes))].sort(),
      selectors: counts(pending.map(r => r.selector)),
      subgroups: counts(pending.map(r => r.subgroup)),
    });
  }
  return output;
}

function counts(values: string[]) {
  return Object.fromEntries(Object.entries(Object.groupBy(values, value => value))
    .map(([key, list]) => [key, list?.length]));
}
