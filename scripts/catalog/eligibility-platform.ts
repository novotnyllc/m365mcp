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
  function readOnlyUserLink(property: string, type: string) {
    const key = row.version + ":resources/user.md";
    const prefix = "|" + property + "|[" + type + "](";
    const lines = input.resourcePages?.get(key)?.split("\n").filter(line => line.startsWith(prefix));
    assert(lines?.length === 1 && lines[0] && /\bRead-[Oo]nly\./.test(lines[0]), "review user relationship " + property);
    references.add(key);
  }
  // Drift guard for projections whose documented methods are part of the
  // proof. An unlisted operation on its own never establishes a restriction.
  function methods(slug: string, ...expected: string[]) {
    const key = row.version + ":resources/" + slug + ".md";
    const section = input.resourcePages?.get(key)?.split("## Methods")[1]?.split("## ")[0];
    const lines = section?.split("\n").filter(line => /^\|\s*[^\s:|-]/.test(line)).slice(1);
    const links = lines?.map(line => /^\|\s*\[[^\]]+\]\(\.\.\/api\/([\w-]+)\.md\)/.exec(line)?.[1]);
    assert.deepEqual(links?.sort(), expected.sort(), "review documented methods " + key);
    references.add(key);
  }
  function api(slug: string, request: string, scopes: string[]) {
    const key = row.version + ":api/" + slug + ".md";
    assert(input.apiRequests?.get(key)?.has(request) && !input.unsupported?.has(key), "review reference request " + key);
    assert.deepEqual(input.pageScopes.get(key), scopes, "review permission evidence " + key);
    references.add(key);
  }
  function deniedApi(slug: string, request: string) {
    const key = row.version + ":api/" + slug + ".md";
    assert(input.apiRequests?.get(key)?.has(request) && input.unsupported?.has(key) && input.pageScopes.get(key)?.length === 0,
      "review explicit work-account denial " + key);
    references.add(key);
  }
  function exclusion(reason: string) {
    return { kind: "excluded" as const, reason, evidence: Array.from(references).join(", ") };
  }
  return { resource, methods, readOnlyUserLink, api, deniedApi, exclusion };
}

// The stable store relationship explicitly requires a particular set ID.
// Group lists, beta's different model and site-local vocabulary remain open.
const storeCounts = new Map([
  ["sites.termStore.sets.GetCount-dbcc", "/sites/{site-id}/termStore/sets/$count"],
  ["sites.termStores.sets.GetCount-07f9", "/sites/{site-id}/termStores/{store-id}/sets/$count"],
  ["groups.sites.termStore.sets.GetCount-4bca", "/groups/{group-id}/sites/{site-id}/termStore/sets/$count"],
  ["groups.sites.termStores.sets.GetCount-ceb2", "/groups/{group-id}/sites/{site-id}/termStores/{store-id}/sets/$count"],
]);

export function storeSetCount(row: Source, input: Evidence) {
  if (row.topic !== "SharePoint" || row.version !== "v1.0" || row.kind !== "operation" ||
      row.method !== "GET" || storeCounts.get(row.operationId) !== row.path || !input.resourcePages || !input.models ||
      row.documentation.length || row.scopes.length || input.operationEvidence?.get(row.id)?.url) return;

  assert.equal(input.models.get(row.id)?.parent, "microsoft.graph.termStore.setCollectionResponse", "review term count owner");
  const { resource, api, exclusion } = platformEvidence(input, row);
  resource("termstore-store", "This relationship can only be used to load a specific term set.");
  const scopes = ["TermStore.Read.All", "TermStore.ReadWrite.All"];
  api("termstore-set-get", "GET /sites/{}/termStore/sets/{}", scopes);
  api("termstore-group-list-sets", "GET /sites/{}/termStore/groups/{}/sets", scopes);
  return exclusion("Counting all sets through stable store.sets conflicts with its restriction to a specific term set.");
}
