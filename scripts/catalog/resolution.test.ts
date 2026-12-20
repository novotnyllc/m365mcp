import assert from "node:assert/strict";
import test from "node:test";
import { createHash } from "node:crypto";
import { documentationSource, families, type Source } from "./families.ts";
import { resolveSources, trustedReads, verifyCoverage, type Resolution, type Transport } from "./resolution.ts";

const primary: Source = {
  id: "v1.0:example.list", kind: "operation", operationId: "example.list", version: "v1.0",
  topic: "Example", subgroup: "items", method: "GET", path: "/me/items", selector: "me",
  documentation: ["item-list", "other"], scopes: ["Example.Read", "Other.Read"], grouped: ["/me/collection/items"],
  parameters: ["$select"], body: false, unusual: false,
};
const alternate: Source = { ...primary, version: "beta", id: "beta:example.list" };
const alias: Source = { ...primary, id: "v1.0:example.nested", operationId: "example.nested",
  path: "/me/collection/items", grouped: [] };
const gap = documentationSource("beta", "item-list", ["Example.Read"],
  { request: "GET /me/items/{}", topic: "Example", subgroup: "items" });
const transport: Transport = {
  id: "example.items", operationId: "example.list", version: "v1.0", method: "GET", path: "/me/items",
  scope: "Example.Read", documentation: "item-list", target: "me", effect: "read", authority: "example.items",
  projection: '{"id":"id"}', paging: "page", preconditions: "{}",
};
const selected: Resolution = {
  kind: "selected", sourceId: primary.id, reason: "Stable list with the reviewed fields",
  transportId: transport.id, version: "v1.0", method: "GET", path: "/me/items", scope: "Example.Read",
  documentation: "item-list", target: "me", effect: "read", authority: "example.items",
  projection: '{"id":"id"}', paging: "page", preconditions: "{}",
};
const beta: Resolution = { ...selected, kind: "alternate", sourceId: alternate.id, version: "beta",
  reason: "Same task, permissions and result in beta" };
const nested: Resolution = { ...selected, kind: "alias", sourceId: alias.id, path: alias.path,
  reason: "Equivalent navigation in the same account and collection" };
const pages = new Map([
  ["v1.0:api/item-list.md", ["Example.Read"]], ["beta:api/item-list.md", ["Example.Read"]],
  ["v1.0:api/other.md", ["Other.Read"]],
]);
function resolve(rows: Source[], proofs: Resolution[], registry: Transport[] = [transport]) {
  const groups = families([{ topic: "Example", rules: [{ id: "items", classify: row => ({
    task: "list items", target: row.subgroup, effect: "read",
  }) }] }], rows);
  return resolveSources(groups, pages, registry, new Map([["Example", proofs]]));
}

test("explicit registered selection, version alternative and navigation each account for one source", () => {
  const result = resolve([primary, alternate, alias], [beta, nested, selected]);
  assert.deepEqual(result.map(d => d.kind), ["selected", "alternate", "alias"]);
  verifyCoverage(result);
  assert.throws(() => verifyCoverage(resolve([primary, alternate], [selected])), /1 pending/);
  assert.throws(() => verifyCoverage([]), /incomplete/);
});

test("documentation-only route requires its own registration or a cited exclusion", () => {
  const mapped: Resolution = { ...selected, kind: "omission", sourceId: gap.id, version: "beta", path: gap.path ?? "" };
  const exact: Transport = { ...transport, version: "beta", operationId: gap.id, path: "/me/items/{item-id}" };
  verifyCoverage(resolve([gap], [mapped], [exact]));
  assert.throws(() => resolve([gap], [mapped], [{ ...exact, path: "/me/other/{item-id}" }]), /route/);
  assert.throws(() => resolve([gap], [{ ...mapped, kind: "selected" }], [exact]), /primary/);
  const exclusion: Resolution = { kind: "excluded", sourceId: gap.id, evidence: "item-list", reason: "Outside the fixture" };
  verifyCoverage(resolve([gap], [exclusion], []));
  assert.throws(() => resolve([gap], [{ ...exclusion, evidence: "other" }], []), /evidence/);
});

test("no route, authority, scope, page or comparison drift can resolve an alias", () => {
  for (const mismatch of [
    { method: "POST" }, { path: "/users/{id}/items" }, { version: "beta" as const },
    { scope: "Other.Read" }, { documentation: "other" }, { documentation: "invented" },
    { target: "groups" }, { effect: "send" }, { authority: "other" }, { projection: "{}" },
    { paging: "single" }, { preconditions: "changed" }, { reason: "" },
  ]) assert.throws(() => resolve([primary, alias], [selected, { ...nested, ...mismatch }]));
  assert.throws(() => resolve([{ ...primary, grouped: [] }, alias], [selected, nested]), /navigation/);
  assert.throws(() => resolve([primary, { ...alias, subgroup: "shared" }], [selected, nested]), /family target/);
  assert.throws(() => resolve([primary, alias], [nested]), /lacks primary/);
  assert.throws(() => resolve([primary, alternate], [selected, { ...beta, kind: "alias" }]), /navigation/);
});

test("reject stale, duplicate, orphan and unregistered selections", () => {
  assert.throws(() => resolve([primary], [selected, selected]), /overlap/);
  assert.throws(() => resolve([primary], [selected, nested]), /unknown/);
  assert.throws(() => resolve([primary], [selected], []), /unregistered/);
  assert.throws(() => resolve([primary], [selected], [transport, transport]), /duplicate/);
  assert.throws(() => resolve([primary], [selected], [{ ...transport, operationId: "other" }]), /untrusted/);
  assert.throws(() => resolve([primary], [selected], [{ ...transport, method: "POST" }]), /route/);
  assert.throws(() => resolve([primary], [selected], [{ ...transport, scope: "Other.Read" }]), /scope/);
});

test("runtime operation, right and transport must agree before proof review", () => {
  const right = { id: transport.id, effect: "read", scopes: ["Example.Read"],
    limits: createHash("sha256").update(JSON.stringify(transport)).digest("base64url") };
  const operation = { op: transport.id, right: right.id, effect: "read" };
  assert.deepEqual(trustedReads([{ operation, right, transport }]), [transport]);
  assert.throws(() => trustedReads([{ operation, right, transport: { ...transport, paging: "changed" } }]), /limits/);
  assert.throws(() => trustedReads([{ operation, right: { ...right, scopes: ["Example.Write"] }, transport }]), /scope/);
  assert.throws(() => trustedReads([{ operation: { ...operation, op: "other" }, right, transport }]), /authority/);
});

test("a family exclusion cannot conceal or overlap a selection", () => {
  const groups = families([{ topic: "Example", rules: [{ id: "excluded", classify: () => ({
    task: "list items", target: "items", effect: "read", status: "excluded",
    reason: "Administrative fixture", evidence: "item-list",
  }) }] }], [primary]);
  verifyCoverage(resolveSources(groups, pages, [], new Map()));
  const proofs = new Map([["Example", [selected]]]);
  assert.throws(() => resolveSources(groups, pages, [], proofs), /overlap/);
  assert.throws(() => resolveSources(groups, pages, [transport], proofs), /excluded/);
  assert.throws(() => resolveSources(groups.concat(groups), pages, [], new Map()), /duplicate/);
});
