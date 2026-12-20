import assert from "node:assert/strict";
import test from "node:test";
import { documentationSource, families, type Area } from "./families.ts";
import { entryPoints, reviewGroups } from "./resolution-groups.ts";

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

test("scoped review keeps the exact issuing collection separate from child permission and selection", () => {
  const producer = { id: "items.list", operationId: "items", authority: "items.list", version: "v1.0" as const,
    path: "/me/items", method: "GET", scope: "Items.Read", documentation: "get", paging: "page", target: "me",
    effect: "read", projection: '{"id":"id"}', preconditions: '{"produces":{"field":"id","kind":"items.item"}}' };
  const rows = ["PATCH /me/items/{}", "GET /me/items/{}/children/{}", "GET /me/items/{}/range(foo)",
    "GET /me/items/{}/count", "GET /me/settings", "GET /users/{}"].map(request =>
    documentationSource("v1.0", "changes", ["Items.Write"], { topic: "Items", subgroup: "items", request }));
  const inputs = [...sources, ...rows];
  const decisions = [...pending, ...rows.map(s => ({ sourceId: s.id, kind: "pending" as const }))];
  decisions.shift();
  const status = [...decisions, { sourceId: sources[0]?.id ?? "", kind: "omission" as const, transportId: producer.id }];
  const scope = { sources: inputs, pageScopes: new Map([["v1.0:api/changes.md", ["Items.Write"]]]) };
  const matches = entryPoints(families([area], inputs), status, scope, [producer]);
  assert.deepEqual(matches.map(m => m.path), ["/me/items/{}", "/me/items/{}/count", "/me/settings"]);
  assert.equal(matches[0]?.producers[0]?.scope, "Items.Read");
  assert.deepEqual(matches[0]?.references[0]?.scopes, ["Items.Write"]);
  assert.equal(entryPoints(families([area], inputs), status, scope, [{ ...producer, version: "beta" }]).length, 1);
  assert.equal(entryPoints(families([area], inputs), status, evidence, [producer]).length, 0);
});

test("an Inbox-only member reference cannot seed unrelated user-context reviews", () => {
  const source = documentationSource("v1.0", "user-get", ["User.Read.All"], {
    request: "GET /users/{}", topic: "Items", subgroup: "items",
  });
  const lookup = { id: "mail.shared.lookup", operationId: "users.user.ListUser", authority: "mail.shared.lookup",
    version: "v1.0" as const, path: "/users", method: "GET", scope: "User.Read.All", documentation: "user-list",
    paging: "page", target: "users", effect: "read", projection: '{"id":"guid"}',
    preconditions: '{"sharedMailboxMember":true,"produces":{"field":"id","kind":"mail.sharedPeer"}}' };
  const status = [{ sourceId: source.id, kind: "pending" as const },
    { sourceId: "v1.0:users.user.ListUser", kind: "selected" as const, transportId: "people.directory.lookup", siblings: [lookup.id] }];
  const scope = { sources: [source], pageScopes: new Map([["v1.0:api/user-get.md", ["User.Read.All"]]]) };
  assert.deepEqual(entryPoints(families([area], [source]), status, scope, [lookup]), []);
});
