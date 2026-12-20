import assert from "node:assert/strict";
import test from "node:test";
import { defineTeamsChange, type TeamsChangeSpec } from "../../packages/graph/src/change-teams.ts";
import { familyTeamsReads } from "../../packages/graph/src/reads/teams.ts";
import { resolutions } from "./areas/teams.ts";
import { teamRoster, teamRosterPair, teamsProof } from "./resolution-teams.ts";

function action(teamsAction: TeamsChangeSpec["teamsAction"]) {
  const { transport, preflights } = defineTeamsChange({ teamsAction });
  return { ...transport, preflights };
}

test("every Teams action must prove its reviewed sources and destinations in order", () => {
  for (const name of [
    "markUnreadAfter", "hideChat", "unhideChat", "postChat", "mentionChat", "postChannel", "mentionChannel", "replyChannel", "mentionReply", "quoteChat",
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

test("the direct team roster and picker prove separate projections and an exact scoped consumer", () => {
  const primary = resolutions.find(p => p.sourceId === teamRoster);
  assert.ok(primary?.kind === "selected");
  const picker = primary.siblings?.[0];
  assert.ok(picker);
  const registry = new Map(familyTeamsReads.map(r => [r.transport.id, r.transport]));
  const child = registry.get("teams.member");
  assert.ok(child);
  teamRosterPair(primary, picker, registry);
  assert.throws(() => teamRosterPair({ ...primary, preconditions: picker.preconditions }, picker, registry));
  for (const change of [{ authority: primary.authority }, { scope: "TeamMember.ReadWrite.All" },
    { projection: primary.projection }, { preconditions: primary.preconditions }, { path: "/teams/{team-id}/owners" }]) {
    assert.throws(() => teamRosterPair(primary, { ...picker, ...change }, registry));
  }
  assert.throws(() => teamRosterPair(primary, picker, new Map()));
  for (const change of [{ preconditions: child.preconditions.replace("teams.members.select", "teams.members") },
    { projection: picker.projection }, { path: child.path + "/user" }, { scope: "User.Read.All" }]) {
    assert.throws(() => teamRosterPair(primary, picker, new Map([[child.id, { ...child, ...change }]])));
  }
});

test("mark unread requires the caller, exact protected message and earlier timestamp", () => {
  const contract = action("markUnreadAfter");
  const data = JSON.parse(contract.preconditions);
  for (const change of [{ viewer: "other" }, { fields: ["lastMessageReadDateTime"] },
    { lastMessageReadDateTime: undefined }, { requireHidden: true }, { requiresRights: [] },
    { consumes: { chatId: data.consumes.chatId } }, { receiptRevision: undefined }]) {
    assert.throws(() => teamsProof({ ...contract, preconditions: JSON.stringify({ ...data, ...change }) }));
  }
  assert.throws(() => teamsProof({ ...contract, scope: "ChatMessage.Send" }));
  assert.throws(() => teamsProof({ ...contract, preflights: contract.preflights.slice(0, 2) }));
  assert.throws(() => teamsProof({ ...contract, preflights: contract.preflights.map(t => ({
    ...t, projection: t.projection.replace("createdDateTime", "lastModifiedDateTime"),
  })) }));
});
