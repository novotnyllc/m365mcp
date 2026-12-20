import assert from "node:assert/strict";
import test from "node:test";
import { defineChange } from "../../packages/graph/src/change.ts";
import { families, type Source } from "./families.ts";
import { actionProof } from "./resolution-actions.ts";
import { resolveSources, trustedChanges, type Resolution } from "./resolution.ts";

test("the documented sent-items omission requires both separately bound GETs in order", () => {
  const [entry] = trustedChanges([defineChange({ mailAction: "mail.recall" })], []);
  assert(entry);
  const request = "POST /me/mailFolders/sentitems/messages/{}/recall";
  const source: Source = {
    id: "beta:api/message-recall.md#" + request, kind: "documentation", version: "beta", topic: "Mail",
    subgroup: "messages", method: "POST", path: request.slice(5), documentation: "message-recall", request, scopes: ["Mail.ReadWrite"],
  };
  const lookups: Source[] = entry.preflights.map(t => ({
    id: "beta:" + t.operationId, kind: "operation", operationId: t.operationId, version: "beta", topic: "Mail",
    subgroup: "lookup", method: "GET", path: t.path, selector: "me", documentation: [t.documentation],
    grouped: [], unusual: false, body: false, parameters: [], scopes: [t.scope],
  }));
  const groups = families([{ topic: "Mail", rules: [{ id: "fixture", classify: s => ({
    task: "mail", target: "owner", effect: s.method === "GET" ? "read" : "recall",
  }) }] }], [source, ...lookups]);
  const pages = new Map([["beta:api/message-recall.md", ["Mail.ReadWrite"]],
    ["beta:api/message-get.md", ["Mail.Read"]], ["beta:api/mailfolder-get.md", ["Mail.ReadWrite"]]]);
  const checks = entry.preflights.map(t => ({ ...t, sourceId: "beta:" + t.operationId, transportId: t.id, reason: "Review target" }));
  const proof: Resolution = { ...entry, path: request.slice(5), sourceId: source.id, kind: "omission", familyEffect: "recall",
    transportId: entry.id, reason: "Sent items only", preflights: checks };
  const run = (r: Resolution) => resolveSources(groups, pages, [entry], new Map([["Mail", [r]]]));
  assert.deepEqual(run(proof).map(d => d.kind), ["omission", "pending", "pending"]);
  assert.throws(() => run({ ...proof, preflights: checks.slice(1) }), /preflight/);
  assert.throws(() => run({ ...proof, preflights: checks.toReversed() }), /preflight/);
  assert.throws(() => run({ ...proof, familyEffect: "write" }), /action/);
  assert.throws(() => run({ ...proof, preflights: checks.map(c => ({ ...c, consumer: "other" })) }), /preflight/);
});

test("unsubscribe binds the own-user selector, send and remove authority and single message", () => {
  const [entry] = trustedChanges([defineChange({ mailAction: "mail.unsubscribe" })], []);
  assert(entry);
  assert.equal(actionProof(entry)?.effect, "send and delete");
  for (const change of [{ ownOid: false }, { requiresRights: ["mail.read", "mail.send"] }, { body: {} }]) {
    assert.throws(() => actionProof({ ...entry, preconditions: JSON.stringify({ ...JSON.parse(entry.preconditions), ...change }) }));
  }
});
