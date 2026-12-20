import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import test from "node:test";
import { families, type Source } from "./families.ts";
import type { ChangeTransport } from "./resolution.ts";
import { reviewedVersions } from "./resolution-versions.ts";

const pins = JSON.parse(readFileSync(import.meta.dirname + "/../../packages/graph/openapi.lock", "utf8"));

function fixture() {
  const read = { version: "v1.0", id: "items.rename.preflight", consumer: "me.UpdateItems", role: "preflight",
    method: "GET", authority: "items.rename", operationId: "me.GetItems", path: "/me/items/{id}", target: "me",
    documentation: "item-get", paging: "single", scope: "Items.Read", effect: "read", projection: '{"id":"id"}', preconditions: "{}" } as const;
  const change: ChangeTransport = { ...read, id: read.authority, operationId: read.consumer, role: "change", method: "PATCH",
    scope: "Items.Write", documentation: "item-update", effect: "write", projection: '{"title":"string"}',
    preconditions: '{"guard":"etag"}', preflights: [read] };
  const sources: Source[] = ["v1.0", "beta"].flatMap(version => [change, read].map((t): Source => ({
    id: version + ":" + t.operationId, version, kind: "operation", path: t.path, operationId: t.operationId,
    method: t.method, selector: t.target, documentation: [t.documentation], scopes: [t.scope], grouped: [],
    parameters: ["id"], body: t.method === "PATCH", unusual: false, topic: "Items", subgroup: "items",
  })));
  const groups = families([{ topic: "Items", rules: [{ id: "item", classify: s => ({
    task: s.method === "GET" ? "read" : "rename", target: "own", effect: s.method === "GET" ? "read" : "update" }) }] }], sources);
  const evidence = { sources, groupSchemas: new Map(sources.map(s => [s.id, "same"])),
    pageScopes: new Map(sources.map(s => [s.version + ":api/" + (s.kind === "operation" && s.documentation[0]) + ".md", s.scopes])) };
  const decisions: Parameters<typeof reviewedVersions>[1] = sources.map(s => s.id === "v1.0:me.UpdateItems"
    ? { kind: "selected", sourceId: s.id, evidence: change.documentation, transportId: change.id, preflights: ["v1.0:me.GetItems"] }
    : { kind: "pending", sourceId: s.id });
  const digest = createHash("sha256").update(JSON.stringify([change])).digest("hex");
  const review = [change.operationId, [change.id], digest, "Only title may change."] as const;
  return { evidence, decisions, change, groups,
    apply: () => reviewedVersions(groups, decisions, evidence, [change], pins, [review]) };
}

test("a reviewed alternate keeps one decision and independent version-specific preflight evidence", () => {
  const f = fixture();
  const rows = f.apply();
  assert.equal(rows.length, 4);
  assert.equal(rows[2]?.kind, "alternate");
  assert.deepEqual(rows[2]?.preflights, ["beta:me.GetItems"]);
  assert.equal(rows[3]?.kind, "pending");
  assert.equal(f.decisions[2]?.kind, "pending");
  assert.throws(() => reviewedVersions(f.groups, rows, f.evidence, [f.change], pins, [
    [f.change.operationId, [f.change.id], "", "Duplicate decision"],
  ]), /overlapping/);
});

test("version proofs fail on independent authority, projection, effect, paging, evidence or helper drift", () => {
  for (const key of ["target", "authority", "projection", "effect", "preconditions", "paging", "scope", "path", "method"]) {
    const f = fixture();
    Object.assign(f.change, { [key]: "changed" });
    assert.throws(f.apply, key);
  }
  for (const id of ["me.GetItems", "me.UpdateItems"]) {
    const f = fixture();
    f.evidence.groupSchemas.set("beta:" + id, "changed");
    assert.throws(f.apply, /wire declaration/);
  }
  const f = fixture();
  f.evidence.pageScopes.delete("beta:api/item-get.md");
  assert.throws(f.apply, /version evidence/);
  const g = fixture();
  Object.assign(g.change.preflights[0]!, { projection: "{}" });
  assert.throws(g.apply, /changed transport/);
  const h = fixture();
  Object.assign(h.decisions[3]!, { kind: "excluded" });
  assert.throws(h.apply, /version evidence/);
});

test("a documented alternate preserves the original selector, projection and both page permissions", () => {
  const page = "api/photo.md";
  const request = "GET /me/photo/$value";
  const operation = page + "#" + request;
  const scope = "User.Read";
  const sources: Source[] = ["v1.0", "beta"].map(version => ({
    kind: "documentation", id: version + ":" + operation, version, method: "GET", path: "/me/photo/$value",
    request, documentation: "photo", scopes: [scope], subgroup: "profile", topic: "People",
  }));
  const groups = families([{ topic: "People", rules: [{ id: "profile", classify: () => ({
    task: "read photo", target: "own", effect: "read" }) }] }], sources);
  const t = { version: "v1.0", method: "GET", effect: "read", id: "people.photo", authority: "people.photo", scope,
    operationId: "v1.0:" + operation, documentation: "photo", target: "me", path: "/me/photo/$value", projection: '{"photo":"string"}',
    preconditions: '{"binary":"photo"}', paging: "single" } as const;
  const decisions = [{ sourceId: t.operationId, kind: "omission" as const, transportId: t.id, evidence: t.documentation },
    { sourceId: "beta:" + operation, kind: "pending" as const }];
  const apiRequests = new Map(sources.map(s => [s.version + ":" + page, new Set([request])]));
  const pageScopes = new Map(sources.map(s => [s.version + ":" + page, s.scopes]));
  const digest = createHash("sha256").update(JSON.stringify([t])).digest("hex");
  const apply = () => reviewedVersions(groups, decisions, { sources, pageScopes, apiRequests }, [t], pins, [
    [operation, [t.id], digest, "Only the signed-in photo"],
  ]);
  assert.equal(apply()[1]?.kind, "alternate");
  apiRequests.set("beta:" + page, new Set(["GET /users/{}/photo/$value"]));
  assert.throws(apply, /documentation proof/);
  apiRequests.set("beta:" + page, new Set([request]));
  pageScopes.delete("v1.0:" + page);
  assert.throws(apply, /documentation proof/);
});
