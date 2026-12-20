import assert from "node:assert/strict";
import test from "node:test";
import { profilePair, profilePairs } from "./resolution-profile.ts";
import type { SiblingProof, Transport } from "./resolution.ts";

test("profile selectors are narrower, independently authorized and bound to a single item collection", () => {
  const id = "people.profile.emails";
  const first: SiblingProof = { kind: "selected", sourceId: "beta:me.profile.ListEmails", version: "beta", effect: "read",
    target: "me", method: "GET", transportId: id, authority: id, scope: "User.Read", paging: "page", reason: "Read emails.",
    path: "/me/profile/emails", documentation: "profile-list-emails", projection: '{"address":{"nullable":"string"},"type":{"nullable":"string"}}',
    preconditions: "{}" };
  const kind = id + ".select";
  const second = { ...first, authority: kind, transportId: kind, projection: '{"id":"id","type":{"nullable":"string"}}',
    preconditions: JSON.stringify({ produces: { field: "id", kind } }) };
  const item = id + ".visibility";
  const child: Transport = { ...first, id: item, authority: item, operationId: "me.profile.GetEmails", documentation: "itememail-get",
    path: first.path + "/{itemEmail-id}", paging: "single",
    preconditions: JSON.stringify({ args: { entryId: "id" }, ids: { "itemEmail-id": "entryId" },
      consumes: { entryId: { kind, from: [kind] } } }),
    projection: '{"id":"id","allowedAudiences":{"nullable":"string"},"lastModifiedDateTime":{"nullable":"string"}}' };
  const registry = new Map([[item, child]]);
  assert.equal(profilePairs.size, 22);
  profilePair(first, second, registry);
  for (const change of [{ authority: id }, { scope: "User.Read.All" }, { sourceId: "beta:me.profile.ListPhones" },
    { projection: first.projection }, { preconditions: "{}" }]) {
    assert.throws(() => profilePair(first, { ...second, ...change }, registry));
  }
  assert.throws(() => profilePair(first, second, new Map()));
  child.preconditions = child.preconditions.replace("emails", "phones");
  assert.throws(() => profilePair(first, second, registry));
});

test("the resolver records one primary list plus its protected selector and visibility item", async () => {
  const { resolveSources } = await import("./resolution.ts");
  const list = "people.profile.names";
  const select = list + ".select";
  const visibility = list + ".visibility";
  const first: Transport = { id: list, authority: list, version: "beta", target: "me", effect: "read", scope: "User.Read",
    method: "GET", path: "/me/profile/names", operationId: "me.profile.ListNames", documentation: "profile-list-names",
    projection: '{"displayName":{"nullable":"string"},"languageTag":{"nullable":"string"}}', paging: "page", preconditions: "{}" };
  const second = { ...first, id: select, authority: select, projection: '{"id":"id","displayName":{"nullable":"string"}}',
    preconditions: JSON.stringify({ produces: { field: "id", kind: select } }) };
  const item = { ...first, id: visibility, authority: visibility, path: first.path + "/{personName-id}",
    operationId: "me.profile.GetNames", documentation: "personname-get", paging: "single",
    preconditions: JSON.stringify({ args: { entryId: "id" }, ids: { "personName-id": "entryId" },
      consumes: { entryId: { kind: select, from: [select] } } }),
    projection: '{"id":"id","allowedAudiences":{"nullable":"string"},"lastModifiedDateTime":{"nullable":"string"}}' };
  const proof = (t: Transport): SiblingProof => ({ ...t, transportId: t.id, kind: "selected",
    sourceId: "beta:" + t.operationId, reason: "Check the same signed-in profile." });
  const rows = [first, item].map(t => ({ topic: "People", task: t.id, target: "me", effect: "read", status: "review" as const,
    members: [{ reason: undefined, evidence: undefined, rule: "profile", source: { id: proof(t).sourceId, version: "beta",
      topic: "People", subgroup: "profile", method: "GET", path: t.path, kind: "operation" as const, selector: "me",
      scopes: [t.scope], documentation: [t.documentation], operationId: t.operationId, grouped: [], unusual: false,
      parameters: [], body: false } }] }));
  const scopes = new Map([first, item].map(t => ["beta:api/" + t.documentation + ".md", [t.scope]]));
  const approvals = new Map([["People", [{ ...proof(first), siblings: [proof(second)] }, proof(item)]]]);
  const decisions = resolveSources(rows, scopes, [first, second, item], approvals);
  assert.equal(decisions.length, 2);
  assert.deepEqual(decisions[0]?.siblings, [select]);
});

test("colleague selector siblings require the current member, the same projection and the matching protected entry", async () => {
  const { resolutions } = await import("./areas/people.ts");
  const { facetReads } = await import("../../packages/graph/src/reads/people-facets.ts");
  const registry = new Map(facetReads.map(r => [r.right.id, r.transport]));
  const lists = resolutions.filter(t => t.kind === "selected" && t.target === "users" && t.siblings?.length);
  assert.equal(lists.length, 9);
  for (const first of lists) {
    assert(first.kind === "selected" && first.siblings?.length === 1);
    const second = first.siblings[0]!;
    const detailId = first.transportId + ".detail";
    const detail = registry.get(detailId);
    assert(detail);
    profilePair(first, second, registry);
    for (const change of [{ scope: "User.ReadBasic.All" }, { target: "me" }, { preconditions: first.preconditions },
      { authority: first.authority }, { projection: first.projection }, { path: "/users/{user-id}/profile/notes" }]) {
      assert.throws(() => profilePair(first, { ...second, ...change }, registry));
    }
    const copy = new Map(registry);
    copy.delete(detailId);
    assert.throws(() => profilePair(first, second, copy));
    copy.set(detailId, { ...detail, preconditions: detail.preconditions.replace('"parents":["userId"]', '"parents":[]') });
    assert.throws(() => profilePair(first, second, copy));
  }
});
