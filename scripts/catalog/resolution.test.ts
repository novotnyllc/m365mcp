import assert from "node:assert/strict";
import test from "node:test";
import { comparisons } from "./resolution-groups.ts";
import { defineRead } from "../../packages/graph/src/contracts.ts";
import { evidenceReads } from "../../packages/graph/src/registry.ts";
import { documentationSource, families, type Source } from "./families.ts";
import { resolveSources, trustedReads, verifyCoverage, type Resolution, type Transport } from "./resolution.ts";

test("the offline registry contains only independently validated read contracts", () => {
  const transports = trustedReads(evidenceReads);
  assert.ok(transports.some(t => t.id === "meetings.online.get"));
  const producers = new Map(evidenceReads.map(read => [read.operation.op, read.references?.produces?.kind]));
  for (const { references } of evidenceReads) {
    for (const { kind, from } of Object.values(references?.consumes ?? {})) {
      for (const op of from) assert.equal(producers.get(op), kind, "Missing or incompatible producer " + op);
    }
  }
});

const primary: Source = {
  id: "v1.0:example.list", kind: "operation", operationId: "example.list", version: "v1.0",
  topic: "Example", subgroup: "items", method: "GET", path: "/me/items", selector: "me",
  documentation: ["item-list", "other"], scopes: ["Example.Read", "Other.Read"], grouped: ["/me/collection/items"],
  parameters: ["$select"], body: false, unusual: false,
};
const alternate: Source = { ...primary, version: "beta", id: "beta:example.list" };
const alias: Source = { ...primary, id: "v1.0:example.nested", operationId: "example.nested",
  path: "/me/collection/items", grouped: [primary.path] };
const gap = documentationSource("beta", "item-list", ["Example.Read"],
  { request: "GET /me/items/{}", topic: "Example", subgroup: "items" });
const transport: Transport = {
  id: "example.items", operationId: "example.list", version: "v1.0", method: "GET", path: "/me/items",
  scope: "Example.Read", documentation: "item-list", target: "me", effect: "read", authority: "example.items",
  projection: '{"title":"string"}', paging: "page", preconditions: "{}",
};
const selected: Resolution = {
  kind: "selected", sourceId: primary.id, reason: "Stable list with the reviewed fields",
  transportId: transport.id, version: "v1.0", method: "GET", path: "/me/items", scope: "Example.Read",
  documentation: "item-list", target: "me", effect: "read", authority: "example.items",
  projection: '{"title":"string"}', paging: "page", preconditions: "{}",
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
  assert.throws(() => resolve([primary, { ...alias, grouped: [] }], [selected, nested]), /navigation/);
  assert.throws(() => resolve([primary, { ...alias, parameters: ["parentId", "$select"] }], [selected, nested]), /parameters/);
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

test("registered reads must come from the runtime compiler under independent rights", () => {
  const spec = {
    op: "example.items", topic: "example.items", source: "Example", label: { en: "List", es: "Lista", ja: "一覧" },
    description: "List items.", terms: "items", example: {}, revision: "1", scope: "Example.Read",
    target: "me", effect: "read", version: "v1.0", method: "GET", path: "/me/items", operationId: "example.list",
    documentation: "item-list", paging: "page", fields: { title: "string" },
  } as const;
  const entry = defineRead(spec);
  const registered = trustedReads([entry]);
  assert.deepEqual(registered, [transport]);
  verifyCoverage(resolve([primary], [selected], registered));
  assert.throws(() => trustedReads([{ ...entry }]), /untrusted/);
  assert.throws(() => trustedReads([entry, entry]), /duplicate/);
  assert.throws(() => trustedReads([defineRead({ ...spec, op: "mail.move" })]), /reserved/);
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

test("documentation twins and versions retain independent scope and route evidence", () => {
  const request = { request: "GET /me/items/{}", topic: "Example", subgroup: "items" };
  const twin = documentationSource("beta", "another-list", ["Example.Read"], request);
  const stable = documentationSource("v1.0", "item-list", ["Example.Read"], request);
  const groups = families([{ topic: "Example", rules: [{ id: "items", classify: () => ({
    task: "read item", target: "own item", effect: "read",
  }) }] }], [gap, twin, stable]);
  const anchor: Resolution = { ...selected, sourceId: gap.id, version: "beta", kind: "omission", path: gap.path ?? "" };
  const sibling: Resolution = { ...anchor, sourceId: twin.id, kind: "twin", documentation: "another-list" };
  const other: Resolution = { ...anchor, sourceId: stable.id, kind: "alternate", version: "v1.0" };
  const exact: Transport = { ...transport, version: "beta", operationId: gap.id, path: "/me/items/{item-id}" };
  function check(scopes: string[], proof = sibling) {
    const refs = new Map(pages).set("beta:api/another-list.md", scopes);
    return resolveSources(groups, refs, [exact], new Map([["Example", [anchor, proof, other]]]));
  }
  verifyCoverage(check(["Example.Read"]));
  assert.throws(() => check(["Example.ReadWrite"]), /delegated scope/);
  assert.throws(() => check(["Example.Read"], { ...sibling, path: "/drives/{}/items/{}" }), /route/);
  assert.throws(() => check(["Example.Read"], { ...sibling, paging: "single" }), /paging/);
});

test("a mail move preflight confers no folder read without a separately registered, scoped proof", () => {
  const folder: Source = {
    ...primary, id: "v1.0:me.GetMailFolders", operationId: "me.GetMailFolders", topic: "Mail",
    path: "/me/mailFolders/{mailFolder-id}", documentation: ["mailfolder-get"], scopes: ["Mail.ReadWrite", "Mail.Read"],
  };
  const read: Transport = { ...transport, operationId: folder.operationId, path: folder.path, paging: "single",
    scope: "Mail.Read", documentation: "mailfolder-get", authority: "mail.folder", id: "mail.folder" };
  const reuse: Resolution = { ...read, kind: "reuse", transportId: read.id, sourceId: folder.id, reason: "Read folder name independently" };
  const refs = new Map([["v1.0:api/mailfolder-get.md", ["Mail.ReadWrite", "Mail.Read"]]]);
  const proofs = new Map([["Mail", [reuse]]]);
  assert.deepEqual(resolveSources([], refs, [], new Map(), [folder]), []);
  assert.throws(() => resolveSources([], refs, [read], new Map(), [folder]), /untrusted/);
  assert.throws(() => resolveSources([], refs, [], proofs, [folder]), /unregistered/);
  assert.throws(() => resolveSources([], refs, [read], proofs, []), /invalid auxiliary/);
  assert.throws(() => resolveSources([], refs, [read], new Map([["Mail", [{ ...reuse, scope: "Mail.ReadWrite" }]]]), [folder]), /invalid auxiliary/);
  assert.equal(resolveSources([], refs, [read], proofs, [folder])[0]?.kind, "reuse");
});

test("pending comparisons report exact authorities, reciprocal routes and local permission gaps without promotion", () => {
  const sources = [primary, alternate, alias];
  const groups = families([{ topic: "Example", rules: [{ id: "items", classify: () => ({
    task: "list items", target: "own", effect: "read",
  }) }] }], sources);
  const decisions = resolve(sources, [selected]);
  const report = comparisons(groups, decisions, { sources, pageScopes: new Map([["v1.0:api/item-list.md", ["Example.Read"]]]),
    groupSchemas: new Map([[primary.id, "one"], [alias.id, "one"], [alternate.id, "two"]]) }, [transport]);
  assert.deepEqual(report.map(c => [c.sourceId, c.relation, c.authority, c.citing, c.declarations]), [
    [alternate.id, "version", transport.id, [], "different"], [alias.id, "navigation", transport.id, ["item-list"], "same"],
  ]);
  assert.throws(() => verifyCoverage(decisions), /2 pending/);
});
