import assert from "node:assert/strict";
import test from "node:test";
import { documentationSource, families, type Area } from "./families.ts";
import { reviewGroups } from "./resolution-groups.ts";

const area: Area = { topic: "Items", rules: [{ id: "items", classify: () => ({
  target: "own", task: "get item", effect: "read",
}) }] };
const sources = ["v1.0", "beta"].map(v => documentationSource(v, "get", ["Items.Read"], {
  request: "GET /me/items/{}", topic: "Items", subgroup: "items",
}));
const pending = sources.map(s => ({ sourceId: s.id, kind: "pending" as const }));
const groups = families([area], sources);
const evidence = { sources, pageScopes: new Map() };

test("group replay binds member identity, scope evidence, family and decision independently of input order", () => {
  const result = reviewGroups(groups, pending, evidence);
  assert.deepEqual(result.map(r => [r.stable, r.beta, r.bucket]), [[1, 1, "scoped-documentation"]]);
  assert.deepEqual(reviewGroups(families([area], sources.toReversed()), pending.toReversed(), evidence), result);
  for (const change of [{ scopes: ["Items.Write"] }, { path: "/me/other/{}" }]) {
    assert.notEqual(reviewGroups(families([area], sources.map(s => ({ ...s, ...change }))), pending, evidence)[0]?.digest,
      result[0]?.digest);
  }
  assert.notEqual(reviewGroups(groups.map(g => ({ ...g, target: "other" })), pending, evidence)[0]?.digest, result[0]?.digest);
  assert.notEqual(reviewGroups(groups, pending.map(d => ({ ...d, reason: "changed" })), evidence)[0]?.digest, result[0]?.digest);
  assert.throws(() => reviewGroups(groups, pending.slice(1), evidence), /missing/);
  assert.throws(() => reviewGroups(groups, [...pending, ...pending], evidence), /duplicate/);
  assert.throws(() => reviewGroups(groups, [...pending, { sourceId: "other", kind: "pending" }], evidence), /unmatched/);
});
