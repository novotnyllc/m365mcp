import assert from "node:assert/strict";
import test from "node:test";
import { inventory, requireCoverage, sourceDigest } from "../catalog.ts";
import { classify, families, review, type Area, type Evidence, type Source } from "./families.ts";

const operation: Source = {
  kind: "operation", id: "v1.0:me.Read", version: "v1.0", topic: "Mail", subgroup: "messages",
  method: "GET", path: "/me/messages", operationId: "me.Read", documentation: ["user-list-messages"],
  scopes: ["Mail.Read"], body: false, parameters: [], grouped: ["/other"], selector: "me", unusual: false,
};
const gap: Source = {
  kind: "documentation", id: "beta:api/message-recall.md#POST /me/messages/{}/recall", version: "beta",
  topic: "Mail", subgroup: "messages", method: "POST", path: "/me/messages/{}/recall", request: "POST /me/messages/{}/recall",
  documentation: "message-recall", scopes: [],
};
const list = { task: "list messages", target: "own mailbox", effect: "read" };
const recall = { task: "recall message", target: "sent items", effect: "recall" };
const area: Area = { topic: "Mail", rules: [
  { id: "list", classify: row => row.method === "GET" && row.path === operation.path ? list : undefined },
  { id: "recall", classify: row => row.kind === "documentation" && row.request === gap.request ? recall : undefined },
] };

test("operation and missing request retain distinct evidence without granting access", () => {
  assert.deepEqual(review(area, [operation, gap]), [
    { source: operation, family: list, rule: "list" },
    { source: gap, family: recall, rule: "recall" },
  ]);
  assert.equal(classify(area, { ...operation, topic: "Files" }), undefined);
  assert.equal(classify(area, { ...operation, path: "/other" }), undefined);
});

test("stale, changed, conflicting and duplicate rules or sources block review", () => {
  assert.throws(() => review(area, [operation]), /stale/);
  assert.throws(() => review(area, [operation, gap, operation]), /duplicate source/);
  assert.throws(() => review(area, [{ ...operation, method: "POST" }]), /unclassified/);
  assert.throws(() => review({ ...area, rules: [...area.rules, ...area.rules] }, [operation]), /duplicate rule/);
  const extra = { id: "overlap", classify: () => list };
  assert.throws(() => review({ ...area, rules: [...area.rules, extra] }, [operation]), /conflicting/);
});

test("an exclusion requires matching evidence and cannot be promoted to an allow", () => {
  const decision = (status: string, reason: string, evidence: string) => {
    const family = JSON.parse(JSON.stringify({ ...recall, status, reason, evidence }));
    return classify({ topic: area.topic, rules: [{ id: "test", classify: () => family }] }, gap);
  };
  assert.throws(() => decision("allow", "preview only", "message-recall"), /status/);
  assert.throws(() => decision("excluded", " ", "message-recall"), /rationale/);
  assert.throws(() => decision("excluded", "deferred", "user-list-messages"), /evidence/);
  assert.throws(() => decision("excluded", "deferred", "https://example.test/message-recall"), /evidence/);
  assert.equal(decision("excluded", "deferred in this fixture", "message-recall")?.status, "excluded");
});

test("a family never merges exact sources or promotes a new version", () => {
  const beta: Source = { ...operation, id: "beta:me.Read", version: "beta", scopes: ["Mail.ReadBasic"] };
  const original = [operation, gap];
  const added = [...original, beta];
  assert.equal(sourceDigest(original), sourceDigest([gap, operation]));
  assert.notEqual(sourceDigest(added), sourceDigest(original));
  assert.notEqual(sourceDigest(original), sourceDigest([{ ...operation, body: true }, gap]));
  const groups = families([area], added);
  assert.equal(groups.length, 2);
  assert.equal(groups[0]?.status, "review");
  assert.deepEqual(groups[0]?.members.map(m => m.source), [operation, beta]);
  assert.throws(() => families([], original), /missing/);
  assert.throws(() => families([area, area], original), /duplicate/);
});

test("inventory preserves exact page evidence and leaves missing request templates unresolved", () => {
  const pending: Evidence = { sources: [], pageScopes: new Map() };
  const summaries: ReturnType<typeof inventory>[] = [];
  for (const version of ["beta", "v1.0"]) {
    const yaml = `info: {version: ${version}}
paths:
  /me/messages:
    get: {operationId: me.Read, parameters: [{name: $select}]}
  /me/mailFolders/importMime:
    post: {operationId: me.Import}
`;
    const pages = new Map([
      ["list", "```http\nGET /me/messages\n```\n| Delegated (work or school account) | Mail.Read |"],
      ["other-list", "```http\nGET /me/messages\n```\n| Delegated (work or school account) | Mail.ReadBasic |"],
      ["message-recall", "```http\nPOST /me/messages/{id}/recall\n```"],
      ["unknown", "No request template."],
    ]);
    summaries.push(inventory(version, yaml, pages, {
      selected: [], excluded: [{ method: "POST", suffix: "/importMime", reason: "out of scope" }],
    }, () => {}, new Map(), [], [], pending));
    assert.deepEqual(pending.pageScopes.get(version + ":api/list.md"), ["Mail.Read"]);
    assert.deepEqual(pending.pageScopes.get(version + ":api/other-list.md"), ["Mail.ReadBasic"]);
    const missing = pending.sources.find(s => s.id === version + ":api/unknown.md#<no relative request template>");
    assert.ok(missing && missing.method === null && missing.path === null);
  }
  assert.equal(pending.sources.length, 6);
  const matches = review(area, pending.sources);
  assert.equal(matches.length, 4);
  assert.ok(matches.some(m => m.source.id === gap.id));
  assert.ok(matches.every(m => !m.source.id.includes("me.Import")));
  assert.throws(() => requireCoverage(summaries), /incomplete/);
});
