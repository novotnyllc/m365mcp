import assert from "node:assert/strict";
import test from "node:test";
import { defineTeamsChange, type TeamsChangeSpec } from "../../packages/graph/src/change-teams.ts";
import { teamsProof } from "./resolution-teams.ts";

function action(teamsAction: TeamsChangeSpec["teamsAction"]) {
  const { transport, preflights } = defineTeamsChange({ teamsAction });
  return { ...transport, preflights };
}

test("every Teams action must prove its reviewed sources and destinations in order", () => {
  for (const name of [
    "hideChat", "unhideChat", "postChat", "mentionChat", "postChannel", "mentionChannel", "replyChannel", "mentionReply", "quoteChat",
    "reactChat", "reactPost", "reactReply", "unreactChat", "unreactPost", "unreactReply",
    "forwardChat", "forwardPost", "forwardReply",
  ] as const) {
    const contract = action(name);
    const proof = teamsProof(contract);
    assert.equal(proof.sourceId, contract.version + ":" + contract.operationId);
    assert.deepEqual(proof.checks.map(step => [step.sourceId, step.scope, step.documentation, step.paging ?? "single"]),
      contract.preflights.map(step => [step.version + ":" + step.operationId, step.scope, step.documentation, step.paging]));
  }
});

test("forwarding and mentioning require distinct recipient and participant proofs", () => {
  const forward = action("forwardChat");
  assert.throws(() => teamsProof({ ...forward, preflights: forward.preflights.toReversed() }), /misplaced/);
  const mention = action("mentionChannel");
  const data = JSON.parse(mention.preconditions);
  for (const change of [{ fields: ["text"] }, { requiresRights: [] }, { teamsAction: "postChannel" }]) {
    assert.throws(() => teamsProof({ ...mention, preconditions: JSON.stringify({ ...data, ...change }) }));
  }
});

test("chat list actions require exact viewer, current visibility and no send fields", () => {
  for (const name of ["hideChat", "unhideChat"] as const) {
    const t = action(name);
    const data = JSON.parse(t.preconditions);
    for (const change of [{ viewer: "other" }, { fields: ["text"] }, { requireHidden: !data.requireHidden }]) {
      assert.throws(() => teamsProof({ ...t, preconditions: JSON.stringify({ ...data, ...change }) }));
    }
    assert.throws(() => teamsProof({ ...t, scope: "ChatMessage.Send" }));
  }
});
