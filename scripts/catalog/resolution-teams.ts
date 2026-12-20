import assert from "node:assert/strict";
import type { ChangeTransport, Resolution, SiblingProof, Transport } from "./resolution.ts";
import type { Action, Lookup } from "./resolution-actions.ts";

export const teamRoster = "v1.0:teams.ListMembers";

// The existing roster has no selector authority. Bind the separate picker
// to its one consumer and to the same directly joined parent team.
export function teamRosterPair(first: Exclude<Resolution, { kind: "excluded" }>, second: SiblingProof,
  registry: ReadonlyMap<string, Transport>) {
  const path = "/teams/{team-id}/members";
  assert(first.transportId === "teams.members" && second.transportId === "teams.members.select" &&
    [first, second].every(t => t.sourceId === teamRoster && t.kind === "selected" && t.authority === t.transportId &&
      t.version === "v1.0" && t.target === "teams" && t.path === path && t.method === "GET" && t.effect === "read" &&
      t.scope === "TeamMember.Read.All" && t.documentation === "team-list-members" && t.paging === "page"),
  "invalid team member selector");
  const parent = { args: { teamId: "guid" }, ids: { "team-id": "teamId" },
    consumes: { teamId: { kind: "teams.team", from: ["teams.joined"] } } };
  const displayName = { nullable: "string" };
  const roles = [displayName];
  assert.deepEqual(JSON.parse(first.preconditions), parent);
  assert.deepEqual(JSON.parse(first.projection), { displayName, roles });
  assert.deepEqual(JSON.parse(second.preconditions), { ...parent, produces: { field: "id", kind: "teams.member" } });
  assert.deepEqual(JSON.parse(second.projection), { id: "id", displayName });
  const child = registry.get("teams.member");
  assert(child && child.id === "teams.member" && child.authority === child.id && child.target === "teams" &&
    child.version === "v1.0" && child.method === "GET" && child.effect === "read" && child.paging === "single" &&
    child.scope === first.scope && child.documentation === "team-get-members" && child.operationId === "teams.GetMembers" &&
    child.path === path + "/{conversationMember-id}", "invalid team member lookup");
  assert.deepEqual(JSON.parse(child.preconditions), {
    args: { ...parent.args, memberId: "id" }, ids: { ...parent.ids, "conversationMember-id": "memberId" }, skipSelect: true,
    consumes: { ...parent.consumes, memberId: { kind: child.id, from: [second.transportId], parents: ["teamId"] } },
  });
  assert.deepEqual(JSON.parse(child.projection), { id: "id", displayName, roles });
}

type Target = "chat" | "channel" | "message" | "post" | "reply";
type Route = [name: string, operation: string, effect: string, target: Target, page: string];
const channelMessages = "teams.team.channels.channel.messages";
const post = channelMessages + ".chatMessage";
const routes: Route[] = [
  ["markUnreadAfter", "chats.chat.markChatUnreadForUser", "write", "message", "chat-markchatunreadforuser"],
  ["hideChat", "chats.chat.hideForUser", "hide", "chat", "chat-hideforuser"],
  ["unhideChat", "chats.chat.unhideForUser", "unhide", "chat", "chat-unhideforuser"],
  ["postChat", "chats.CreateMessages", "post", "chat", "chat-post-messages"],
  ["postChannel", "teams.channels.CreateMessages", "post", "channel", "channel-post-messages"],
  ["replyChannel", "teams.channels.messages.CreateReplies", "reply", "post", "chatmessage-post-replies"],
  ["quoteChat", "chats.chat.messages.replyWithQuote", "reply", "message", "chatmessage-replywithquote"],
  ["forwardChat", "chats.chat.messages.forwardToChat", "forward", "message", "chatmessage-forwardtochat"],
  ["forwardPost", channelMessages + ".forwardToChat", "forward", "post", "chatmessage-forwardtochat"],
  ["forwardReply", post + ".replies.forwardToChat", "forward", "reply", "chatmessage-forwardtochat"],
];
for (const [target, name, parent] of [
  ["message", "Chat", "chats.chat.messages.chatMessage"], ["post", "Post", post], ["reply", "Reply", post + ".replies.chatMessage"],
] as const) {
  routes.push(["react" + name, parent + ".setReaction", "react", target, "chatmessage-setreaction"],
    ["unreact" + name, parent + ".unsetReaction", "unreact", target, "chatmessage-unsetreaction"]);
}

export const mentions = new Map([
  ["v1.0:chats.CreateMessages", ["teams.postChat", "teams.mentionChat"]],
  ["v1.0:teams.channels.CreateMessages", ["teams.postChannel", "teams.mentionChannel"]],
  ["v1.0:teams.channels.messages.CreateReplies", ["teams.replyChannel", "teams.mentionReply"]],
]);

const conversation: Lookup[] = [
  { sourceId: "v1.0:chats.chat.GetChat", documentation: "chat-get", scope: "Chat.ReadBasic" },
  { sourceId: "v1.0:chats.ListMembers", documentation: "chat-list-members", scope: "Chat.ReadBasic", paging: "page" },
];
const channel: Lookup[] = [
  { sourceId: "v1.0:teams.team.GetTeam", documentation: "team-get", scope: "Team.ReadBasic.All" },
  { sourceId: "v1.0:teams.GetChannels", documentation: "channel-get", scope: "Channel.ReadBasic.All" },
];

export function teamsProof(t: ChangeTransport): Action {
  const p = JSON.parse(t.preconditions);
  const route = routes.find(([name, op]) => t.id === "teams." + name || mentions.get("v1.0:" + op)?.[1] === t.id);
  assert(route && p.guard === "teams" && t.id === "teams." + p.teamsAction, "unknown Teams action");
  const [name, operation, effect, target, page] = route;
  const mention = name !== p.teamsAction;
  const visibility = effect === "hide" || effect === "unhide";
  const personal = visibility || name === "markUnreadAfter";
  const forward = effect === "forward";
  const reaction = effect === "react" || effect === "unreact";
  const chat = target === "chat" || target === "message";
  assert(t.operationId === operation && t.method === "POST" && t.version === (forward ? "beta" : "v1.0") &&
    t.documentation === page && t.effect === "write" && t.scope === (personal ? "Chat.ReadWrite" : chat || forward ? "ChatMessage.Send" : "ChannelMessage.Send") &&
    p.status === (forward ? 200 : reaction || personal ? 204 : 201), "Teams method or effect mismatch");
  assert.deepEqual(p.fields, forward || personal ? [] : reaction ? ["reactionType"] : mention ? ["text", "mentionId"] : ["text"]);
  if (name === "markUnreadAfter") {
    assert(p.viewer === "self" && p.requireHidden === false && p.destination === undefined &&
      p.lastMessageReadDateTime === "earlierSelectedMessage.createdDateTime" && p.receiptRevision === "graph:change-receipt:v2" &&
      t.path === "/chats/{chat-id}/markChatUnreadForUser" && t.preflights.length === 3 &&
      p.args.additionalProperties === false && t.target === "chats", "invalid unread marker");
    assert.deepEqual(p.args.required, ["chatId", "messageId"]);
    assert.deepEqual(Object.keys(p.args.properties), p.args.required);
    assert.deepEqual(p.ids, { "chat-id": "chatId" });
    assert.deepEqual(p.consumes, { chatId: { kind: "teams.chat", from: ["teams.chats"] },
      messageId: { kind: "teams.chatMessage", from: ["teams.chatMessages"], parents: ["chatId"] } });
    assert.deepEqual(p.requiresRights, ["teams.chats", "teams.chatMessages", "teams.chatMembers"]);
    const base = "/chats/{chat-id}";
    assert.deepEqual(t.preflights.map(f => f.path), [base, base + "/members", base + "/messages/{chatMessage-id}"]);
    assert.deepEqual(t.preflights.map(f => JSON.parse(f.projection)), [
      ["id", "chatType", "topic", "isHiddenForAllMembers", "viewpoint.isHidden", "viewpoint.lastMessageReadDateTime"],
      ["@odata.type", "userId", "tenantId", "displayName"],
      ["id", "chatId", "channelIdentity", "replyToId", "messageType", "deletedDateTime", "createdDateTime", "policyViolation", "eventDetail"],
    ]);
    for (const [index, f] of t.preflights.entries()) {
      assert.deepEqual(JSON.parse(f.preconditions), {
        ids: { ...p.ids, ...(index === 2 && { "chatMessage-id": "messageId" }) },
        select: false, destination: false, requireComplete: true,
      });
    }
  }
  if (visibility) {
    assert(p.viewer === "self" && p.requireHidden === (effect === "unhide") && p.destination === undefined &&
      t.path === "/chats/{chat-id}/" + effect + "ForUser" && t.preflights.length === 2, "invalid chat visibility action");
    assert.deepEqual(p.consumes, { chatId: { kind: "teams.chat", from: ["teams.chats"] } });
    assert.deepEqual(p.requiresRights, ["teams.chats", "teams.chatMembers"]);
    assert.deepEqual(JSON.parse(t.preflights[0]?.projection ?? "null"), ["id", "chatType", "topic", "viewpoint.isHidden"]);
  }
  const checks = [...(chat ? conversation : channel)];
  if (target === "message" || target === "post" || target === "reply") {
    const id = target === "message" ? "chats.GetMessages" : target === "post" ? "teams.channels.GetMessages" : "teams.channels.messages.GetReplies";
    checks.push({ sourceId: "v1.0:" + id, documentation: "chatmessage-get", scope: chat ? "Chat.Read" : "ChannelMessage.Read.All" });
  }
  if (mention) {
    assert(p.requiresRights.includes("teams." + name), "missing underlying post authority");
    assert.deepEqual(p.consumes.mentionId.parents, chat ? ["chatId"] : ["teamId", "channelId"]);
    checks.push(chat ? { sourceId: "v1.0:chats.GetMembers", documentation: "chat-get-members", scope: "Chat.ReadBasic" }
      : { sourceId: "v1.0:teams.channels.GetMembers", documentation: "channel-get-members", scope: "ChannelMember.Read.All" });
  }
  if (forward) {
    assert(p.requiresRights.includes("teams.postChat"), "missing destination send authority");
    assert.deepEqual(p.destination, { targetChatId: { kind: "teams.chat", from: ["teams.chats"] } });
    checks.push(...conversation);
  }
  for (const [index, check] of t.preflights.entries()) {
    const read = JSON.parse(check.preconditions);
    const destination = forward && index >= checks.length - conversation.length;
    assert(read.requireComplete === true && read.destination === destination &&
      (!destination || read.ids["chat-id"] === "targetChatId"), "incomplete or misplaced Teams lookup");
  }
  return { topic: "Teams", effect, sourceId: t.version + ":" + operation, checks };
}
