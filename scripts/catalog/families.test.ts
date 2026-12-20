import assert from "node:assert/strict";
import test from "node:test";
import { classify, review, type Area, type Source } from "./families.ts";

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
