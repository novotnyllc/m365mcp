import assert from "node:assert/strict";
import test from "node:test";
import { defineTeamsChange } from "../src/change-teams.ts";

test("Teams compiler accepts only closed action names with pinned read prerequisites", () => {
  for (const input of [{}, { teamsAction: "post" }, { teamsAction: "__proto__" },
    { teamsAction: "postChannel", path: "/other" }, { teamsAction: "postChat", fields: [] }]) {
    assert.throws(() => defineTeamsChange(JSON.parse(JSON.stringify(input))), { code: "unavailable" });
  }
  const forward = defineTeamsChange({ teamsAction: "forwardReply" });
  assert.deepEqual(forward.requiresRights, ["teams.joined", "teams.channels", "teams.posts",
    "teams.replies", "teams.chats", "teams.chatMembers", "teams.postChat"]);
  assert.ok(Object.isFrozen(forward.requiresRights));
  assert.deepEqual(JSON.parse(forward.transport.preconditions).requiresRights, forward.requiresRights);
  assert.equal(forward.transport.version, "beta");
  assert.equal(forward.transport.scope, "ChatMessage.Send");
  assert.equal(forward.transport.path, "/teams/{team-id}/channels/{channel-id}/messages/{chatMessage-id}/replies/forwardToChat");
  assert.deepEqual(forward.preflights.map(step => step.operationId), [
    "teams.team.GetTeam", "teams.GetChannels", "teams.channels.messages.GetReplies", "chats.chat.GetChat", "chats.ListMembers",
  ]);
  assert.ok(forward.preflights.every(step => step.method === "GET" && step.version === "v1.0" && Object.isFrozen(step)));
  assert.ok(forward.requiresProof);
});
