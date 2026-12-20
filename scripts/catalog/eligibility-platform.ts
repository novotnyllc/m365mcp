import assert from "node:assert/strict";
import type { Evidence, Source } from "./families.ts";

// A reference request identifies the product and target. Its permissions
// cannot authorize a generated sibling or prove that the sibling is callable.
export function platformEvidence(input: Evidence, row: Source) {
  const references = new Set<string>();
  function resource(slug: string, ...facts: string[]) {
    const key = row.version + ":resources/" + slug + ".md";
    const page = input.resourcePages?.get(key);
    for (const fact of facts) assert(page?.includes(fact), "review resource evidence " + key + " for " + row.id);
    references.add(key);
  }
  function api(slug: string, request: string, scopes: string[]) {
    const key = row.version + ":api/" + slug + ".md";
    assert(input.apiRequests?.get(key)?.has(request) && !input.unsupported?.has(key), "review reference request " + key);
    assert.deepEqual(input.pageScopes.get(key), scopes, "review permission evidence " + key);
    references.add(key);
  }
  function exclusion(reason: string) {
    return { kind: "excluded" as const, reason, evidence: Array.from(references).join(", ") };
  }
  return { resource, api, exclusion };
}
