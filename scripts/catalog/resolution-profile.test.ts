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
  assert.equal(profilePairs.size, 13);
  profilePair(first, second, registry);
  for (const change of [{ authority: id }, { scope: "User.Read.All" }, { sourceId: "beta:me.profile.ListPhones" },
    { projection: first.projection }, { preconditions: "{}" }]) {
    assert.throws(() => profilePair(first, { ...second, ...change }, registry));
  }
  assert.throws(() => profilePair(first, second, new Map()));
  child.preconditions = child.preconditions.replace("emails", "phones");
  assert.throws(() => profilePair(first, second, registry));
});
