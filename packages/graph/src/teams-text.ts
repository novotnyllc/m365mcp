import { createHash } from "node:crypto";
import { parseFragment, type DefaultTreeAdapterTypes as Tree } from "parse5";
import { z } from "zod";
import type { ReadSpec } from "./contracts.ts";
import { GraphError, object } from "./mail.ts";
import { identifiers } from "./projection.ts";

const chat = "/chats/{chat-id}";
const post = "/teams/{team-id}/channels/{channel-id}/messages/{chatMessage-id}";
const chatId = { kind: "teams.chat", from: ["teams.chats"] };
const nullable = { nullable: "string" };
const textFields = {
  id: "id", text: "string", createdDateTime: nullable, lastModifiedDateTime: nullable,
  mentions: [{ mentionText: "string" }], attachments: [{ name: nullable, contentType: nullable }],
};
const chatMessageId = { kind: "teams.chatMessage", from: ["teams.chatMessages"], parents: ["chatId"] };
const chatMessage = {
  op: "teams.chatMessage", operationId: "chats.GetMessages", path: chat + "/messages/{chatMessage-id}",
  scope: "Chat.Read", args: { chatId: "teamsChatId", messageId: "id" },
  ids: { "chat-id": "chatId", "chatMessage-id": "messageId" }, matchArgs: { chatId: "chatId" },
  consumes: { chatId, messageId: { ...chatMessageId, from: ["teams.chatMessages", "teams.pinnedMessages"] } },
};
const myChatMessage = {
  ...chatMessage, op: "teams.myChatMessage", operationId: "me.chats.GetMessages", path: "/me" + chatMessage.path,
  consumes: {
    chatId: { kind: "teams.chat", from: ["teams.chatViews"] },
    messageId: { kind: "teams.myChatMessage", from: ["teams.myChatMessages"], parents: ["chatId"] },
  },
};
const channelPost = {
  op: "teams.post", operationId: "teams.channels.GetMessages", path: post, scope: "ChannelMessage.Read.All",
  args: { teamId: "guid", channelId: "teamsChannelId", messageId: "id" },
  ids: { "team-id": "teamId", "channel-id": "channelId", "chatMessage-id": "messageId" },
  matchArgs: { "channelIdentity.teamId": "teamId", "channelIdentity.channelId": "channelId" },
  consumes: {
    teamId: { kind: "teams.team", from: ["teams.joined"] },
    channelId: { kind: "teams.channel", from: ["teams.channels", "teams.primaryChannel"], parents: ["teamId"] },
    messageId: { kind: "teams.post", from: ["teams.posts"], parents: ["teamId", "channelId"] },
  },
};
const channelReply = {
  op: "teams.reply", operationId: "teams.channels.messages.GetReplies", path: post + "/replies/{chatMessage-id1}",
  scope: channelPost.scope, args: { ...channelPost.args, replyId: "id" },
  ids: { ...channelPost.ids, "chatMessage-id1": "replyId" },
  matchArgs: { ...channelPost.matchArgs, replyToId: "messageId" },
  consumes: { ...channelPost.consumes, replyId: { kind: "teams.reply", from: ["teams.replies"],
    parents: ["teamId", "channelId", "messageId"] } },
};
const member = {
  op: "teams.chatMember", operationId: "chats.GetMembers", path: chat + "/members/{conversationMember-id}",
  scope: "Chat.ReadBasic", args: { chatId: "teamsChatId", memberId: "id" },
  ids: { "chat-id": "chatId", "conversationMember-id": "memberId" },
  consumes: { chatId, memberId: { kind: "teams.chatMember", from: ["teams.chatMembers"], parents: ["chatId"] } },
  fields: { id: "id", displayName: nullable, roles: [nullable], userId: "guid" },
  produces: { field: "userId", kind: "teams.participant" },
};

// A pin is the underlying chat message ID. Inline content IDs are a separate
// resource and must stay opaque even when their value encodes a location.
const references = [
  {
    op: "teams.pinnedMessages", operationId: "chats.ListPinnedMessages", path: chat + "/pinnedMessages",
    documentation: "chat-list-pinnedmessages", scope: "Chat.Read", args: { chatId: "teamsChatId" },
    ids: { "chat-id": "chatId" }, consumes: { chatId }, produces: { field: "id", kind: "teams.chatMessage" },
  },
  ...([
    [chatMessage, "teams.chatHosted", "chats.messages.ListHostedContents"],
    [channelPost, "teams.postHosted", "teams.channels.messages.ListHostedContents"],
    [channelReply, "teams.replyHosted", "teams.channels.messages.replies.ListHostedContents"],
  ] as const).map(([parent, op, operationId]) => ({
    op, operationId, path: parent.path + "/hostedContents", documentation: "chatmessage-list-hostedcontents",
    scope: parent.scope, args: parent.args, ids: parent.ids,
    consumes: parent === chatMessage ? { chatId, messageId: chatMessageId } : parent.consumes,
    produces: { field: "id", kind: op },
  })),
];

const hostedItems = references.filter(route => route.documentation === "chatmessage-list-hostedcontents").map(route => ({
  op: route.op + "Item", operationId: route.operationId.replace(".ListHostedContents", ".GetHostedContents"),
  path: route.path + "/{chatMessageHostedContent-id}", documentation: "chatmessagehostedcontent-get",
  scope: route.scope, args: { ...route.args, hostedId: "id" }, ids: { ...route.ids, "chatMessageHostedContent-id": "hostedId" },
  consumes: { ...route.consumes, hostedId: { kind: route.op, from: [route.op], parents: Object.keys(route.args) } },
  fields: { id: "id" }, produces: undefined,
}));

export const accessSegment = "doesUserHaveAccess(userId='@userId',tenantId='@tenantId',userPrincipalName='@userPrincipalName')";
const channelAccess = {
  op: "teams.myChannelAccess", operationId: "teams.team.channels.channel.doesUserHaveAccess",
  path: "/teams/{team-id}/channels/{channel-id}/" + accessSegment,
  documentation: "channel-doesuserhaveaccess", scope: "ChannelMember.Read.All",
  args: { teamId: "guid", channelId: "teamsChannelId" }, ids: { "team-id": "teamId", "channel-id": "channelId" },
  consumes: { teamId: channelPost.consumes.teamId, channelId: channelPost.consumes.channelId },
  fields: { value: "boolean" },
};
const ownLocale = {
  op: "teams.myLocale", operationId: "users.GetTeamwork", path: "/users/{user-id}/teamwork",
  documentation: "userteamwork-get", scope: "UserTeamwork.Read", args: undefined, ids: undefined,
  consumes: undefined, fields: { locale: "string" },
};

const userChat = {
  path: "/users/{user-id}" + chat, scope: "Chat.ReadBasic", args: { chatId: "teamsChatId" },
  ids: { "chat-id": "chatId" }, consumes: { chatId: myChatMessage.consumes.chatId },
};
const userMessage = {
  path: userChat.path + "/messages/{chatMessage-id}", scope: "Chat.Read",
  args: chatMessage.args, ids: chatMessage.ids,
  consumes: { ...userChat.consumes, messageId: { kind: "teams.userMessage", from: ["teams.userMessages"], parents: ["chatId"] } },
};
const userChats = [
  {
    ...userChat, op: "teams.userChat", operationId: "users.GetChats", documentation: "chat-get",
    fields: { id: "teamsChatId", chatType: "string", createdDateTime: nullable, lastUpdatedDateTime: nullable },
  },
  {
    ...userChat, op: "teams.userChatMembers", operationId: "users.chats.ListMembers", documentation: "chat-list-members",
    path: userChat.path + "/members", paging: "page", skipTop: true, fields: { id: "id", displayName: nullable },
    produces: { field: "id", kind: "teams.userChatMember" },
  },
  {
    op: "teams.userChatMember", operationId: "users.chats.GetMembers", documentation: "chat-get-members",
    path: userChat.path + "/members/{conversationMember-id}", scope: userChat.scope, args: member.args, ids: member.ids,
    consumes: { ...userChat.consumes, memberId: { kind: "teams.userChatMember", from: ["teams.userChatMembers"], parents: ["chatId"] } },
    fields: { id: "id", displayName: nullable, roles: [nullable] },
  },
  {
    ...userChat, op: "teams.userMessages", operationId: "users.chats.ListMessages", documentation: "chat-list-messages",
    path: userChat.path + "/messages", scope: userMessage.scope, paging: "page", pagingKey: "$skiptoken",
    matchArgs: chatMessage.matchArgs, produces: { field: "id", kind: "teams.userMessage" },
    fields: { id: "id", messageType: "string", createdDateTime: nullable, lastModifiedDateTime: nullable, deletedDateTime: nullable },
  },
  {
    ...userMessage, op: "teams.userMessage", operationId: "users.chats.GetMessages", documentation: "chatmessage-get",
    teamsText: true, fields: textFields, matchArgs: chatMessage.matchArgs,
  },
  {
    ...userMessage, op: "teams.userHosted", operationId: "users.chats.messages.ListHostedContents",
    documentation: "chatmessage-list-hostedcontents", path: userMessage.path + "/hostedContents", paging: "page", skipTop: true,
    fields: { id: "id" }, produces: { field: "id", kind: "teams.userHosted" },
  },
  {
    op: "teams.userHostedItem", operationId: "users.chats.messages.GetHostedContents", documentation: "chatmessagehostedcontent-get",
    path: userMessage.path + "/hostedContents/{chatMessageHostedContent-id}", scope: userMessage.scope,
    args: { ...userMessage.args, hostedId: "id" }, ids: { ...userMessage.ids, "chatMessageHostedContent-id": "hostedId" },
    consumes: { ...userMessage.consumes, hostedId: { kind: "teams.userHosted", from: ["teams.userHosted"], parents: ["chatId", "messageId"] } },
    fields: { id: "id" },
  },
];
const participantTeams = {
  op: "teams.participantTeams", operationId: "users.ListJoinedTeams", documentation: "user-list-joinedteams",
  path: "/users/{user-id}/joinedTeams", scope: "Team.ReadBasic.All", paging: "page", skipTop: true,
  args: { userId: "guid" }, ids: { "user-id": "userId" },
  consumes: { userId: { kind: "teams.participant", from: ["teams.chatMember"], global: true } },
  fields: { displayName: "string", isArchived: { nullable: "boolean" } },
};

const sectionPath = "/users/{user-id}/teamwork/sections";
const section = {
  args: { sectionId: "id" }, ids: { "teamworkSection-id": "sectionId" },
  consumes: { sectionId: { kind: "teams.section", from: ["teams.sections"] } },
};
const sections = [
  {
    op: "teams.sections", operationId: "users.teamwork.ListSections", path: sectionPath,
    documentation: "userteamwork-list-sections", args: undefined, ids: undefined, consumes: undefined,
    produces: { field: "id", kind: "teams.section" }, fields: { id: "id", displayName: "string" },
  },
  {
    ...section, op: "teams.section", operationId: "users.teamwork.GetSections", path: sectionPath + "/{teamworkSection-id}",
    documentation: "teamworksection-get", paging: "single", skipTop: undefined, produces: undefined,
    fields: { id: "id", displayName: "string", sortType: "string", lastModifiedDateTime: "string" },
  },
  {
    ...section, op: "teams.sectionItems", operationId: "users.teamwork.sections.ListItems",
    path: sectionPath + "/{teamworkSection-id}/items", documentation: "teamworksection-list-items", produces: undefined,
    fields: { itemType: "string", createdDateTime: "string", lastModifiedDateTime: "string" },
  },
];

export function validateTeams(spec: ReadSpec) {
  const custom = sections.find(r => r.op === spec.op || r.operationId === spec.operationId || r.path === spec.path);
  if (custom) {
    const expected = {
      source: "Teams", target: "users", method: "GET", version: "beta", scope: "TeamworkSection.Read",
      paging: "page", skipSelect: true, skipTop: true, teamsSelf: true, teamsText: undefined, teamsUser: undefined,
      pagingKey: undefined, filter: undefined, matchArgs: undefined, expandParent: undefined, ...custom,
    };
    if (Object.entries(expected).some(([key, value]) => JSON.stringify(spec[key as keyof typeof spec]) !== JSON.stringify(value))) {
      throw new Error("Invalid Teams section selector");
    }
    return;
  }
  const user = [...userChats, participantTeams].find(r => r.op === spec.op || r.operationId === spec.operationId || r.path === spec.path);
  if (user) {
    const expected = {
      source: "Teams", target: "users", method: "GET", version: "v1.0", paging: "single", skipSelect: true,
      teamsSelf: user !== participantTeams ? true : undefined, teamsText: undefined, teamsUser: undefined,
      skipTop: undefined, pagingKey: undefined, filter: undefined, matchArgs: undefined, produces: undefined, ...user,
    };
    if (Object.entries(expected).some(([key, value]) => JSON.stringify(spec[key as keyof typeof spec]) !== JSON.stringify(value))) {
      throw new Error("Invalid user Teams selector");
    }
    return;
  }
  const self = [channelAccess, ownLocale].find(r => r.op === spec.op || r.operationId === spec.operationId || r.path === spec.path);
  if (self || "teamsSelf" in spec) {
    if (!self || spec.method !== "GET" || spec.version !== "v1.0" || spec.paging !== "single" || !spec.skipSelect ||
        spec.teamsSelf !== true || spec.filter || spec.matchArgs || spec.produces || spec.teamsUser || spec.teamsText ||
        Object.entries(self).some(([key, value]) => JSON.stringify(spec[key as keyof typeof spec]) !== JSON.stringify(value))) {
      throw new Error("Invalid signed-in Teams selector");
    }
    return;
  }
  const hosted = hostedItems.find(route => route.op === spec.op || route.path === spec.path);
  if (hosted || spec.documentation === "chatmessagehostedcontent-get") {
    if (!hosted || spec.method !== "GET" || spec.version !== "v1.0" || spec.paging !== "single" || !spec.skipSelect ||
        spec.teamsUser || spec.teamsText || spec.filter || spec.matchArgs || Object.entries(hosted).some(([key, value]) =>
          JSON.stringify(spec[key as keyof typeof spec]) !== JSON.stringify(value))) throw new Error("Invalid Teams inline item");
    return;
  }
  const reference = references.find(route => route.op === spec.op || route.path === spec.path);
  if (reference) {
    const expected = { ...reference, fields: { id: "id" } };
    if (spec.method !== "GET" || spec.version !== "v1.0" || spec.paging !== "page" || !spec.skipTop || !spec.skipSelect ||
        spec.teamsUser || spec.teamsText || spec.filter || spec.matchArgs || Object.entries(expected).some(([key, value]) =>
          JSON.stringify(spec[key as keyof typeof spec]) !== JSON.stringify(value))) throw new Error("Invalid Teams reference list");
    return;
  }
  const message = [chatMessage, myChatMessage, channelPost, channelReply].find(route => route.op === spec.op || route.path === spec.path);
  const participant = spec.op === member.op || spec.path === member.path || spec.produces?.kind === member.produces.kind;
  if (!message && !participant && !("teamsText" in spec || "teamsUser" in spec)) return;
  const expected = participant ? { ...member, teamsUser: true, documentation: "chat-get-members",
    teamsText: undefined, matchArgs: undefined } : { ...message, teamsText: true, documentation: "chatmessage-get",
    teamsUser: undefined, fields: textFields, produces: undefined };
  if ((!message && !participant) || spec.method !== "GET" || spec.version !== "v1.0" || spec.paging !== "single" ||
      spec.skipSelect !== true || spec.filter || Object.entries(expected).some(([key, value]) =>
        JSON.stringify(spec[key as keyof typeof spec]) !== JSON.stringify(value))) throw new Error("Invalid Teams detail");
}

function invalid(): never {
  throw new GraphError("provider_error");
}

// Teams supplies a fragment, not a OneNote document. Extract visible text
// from a bounded formatting subset. Never copy attributes or link labels.
function fragment(html: string) {
  if (html.split("<", 2050).length > 2049) throw new GraphError("too_large");
  const root = parseFragment(html, { sourceCodeLocationInfo: true, onParseError: invalid });
  const chunks: string[] = [];
  function visit(node: Tree.ChildNode, depth: number) {
    if (depth > 64) throw new GraphError("too_large");
    if ("value" in node) {
      chunks.push(node.value);
      return;
    }
    if (!("tagName" in node)) return;
    const tag = node.tagName;
    if (tag === "style" || tag === "link" || tag === "base") invalid();
    const block = /^(?:p|div|ol|ul|li|pre|blockquote|h[1-6])$/.test(tag);
    if (!block && !/^(?:b|i|u|s|em|strong|code|span|at)$/.test(tag)) {
      chunks.push(tag === "br" ? "\n" : " ");
      return;
    }
    if (!node.sourceCodeLocation?.endTag || node.attrs.some(({ name, value }) =>
      tag !== "at" || name !== "id" || !/^\d{1,6}$/.test(value))) invalid();
    if (block) chunks.push("\n");
    for (const child of node.childNodes) visit(child, depth + 1);
    if (block) chunks.push("\n");
  }
  for (const child of root.childNodes) visit(child, 0);
  return chunks.join("").split("\n").map(s => s.trim().replace(/ +/g, " ")).filter(Boolean).join("\n");
}

function plain(value: unknown, body = false) {
  if (typeof value !== "string" || !value.isWellFormed() || !value.trim()) invalid();
  if (value.length > (body ? 4096 : 256)) throw new GraphError("too_large");
  const normalized = value.normalize("NFKC");
  if (!body && /[:?&#=%]/.test(normalized)) invalid();
  if (/[<>\p{Cc}\p{Cf}\uFFFD]/u.test(body ? normalized.replace(/[\t\n\r]/g, "") : normalized) ||
      /(?:\/\/|\\|(?:https?|mailto|javascript|data|file|ftp|msteams):|www\.|(?:authkey|access_token|token|code|sig|signature)\s*=)/i.test(normalized)) invalid();
  return value;
}

export { plain as plainTeamsText };

// System-defined sections cannot be queried for items. Exclude them before
// issuing references and reject any unrecognized classification.
export function customSection(row: unknown) {
  if (!object(row) || row["@removed"] !== undefined ||
      (row["@odata.type"] !== undefined && row["@odata.type"] !== "#microsoft.graph.teamworkSection") ||
      (row.sectionType !== "userDefined" && row.sectionType !== "systemDefined")) invalid();
  return row.sectionType === "userDefined";
}

// The allMembers collection includes indirect and cross-tenant participants.
// Bind both identity components without following or exposing membership URLs.
export function accessMember(row: unknown) {
  if (!object(row) || row["@odata.type"] !== "#microsoft.graph.aadUserConversationMember" ||
      row["@removed"] !== undefined || typeof row.userId !== "string" || !identifiers.guid.safeParse(row.userId).success ||
      typeof row.tenantId !== "string" || !identifiers.guid.safeParse(row.tenantId).success) invalid();
  return createHash("sha256").update(JSON.stringify([row.tenantId.toLowerCase(), row.userId.toLowerCase()])).digest("base64url");
}

const checkedViews = new Set([
  "teams.accessMembers", "teams.accessMember",
  "teams.sections", "teams.section", "teams.sectionItems", "teams.participantStatus",
  "teams.channelTag", "teams.channelTags", "teams.channelTagMembers", "teams.channelTagMember",
  "teams.myLocale", "teams.associatedTeams", "teams.myChatMembers", "teams.members.select", "teams.member",
  "teams.userChat", "teams.userChatMembers", "teams.userChatMember", "teams.userMessages", "teams.participantTeams",
]);

export function checkTeamsView(row: unknown, op: string, tid?: string) {
  if (!checkedViews.has(op)) return;
  if (!object(row)) invalid();
  if (row["@removed"] !== undefined && !["teams.myLocale", "teams.associatedTeams", "teams.myChatMembers"].includes(op)) invalid();
  if (op === "teams.sections" || op === "teams.section") {
    if (!customSection(row) || typeof row.displayName !== "string" || row.displayName.length > 50 || !row.displayName.trim()) invalid();
    if (op === "teams.section" && ((row.sortType !== "mostRecent" && row.sortType !== "unreadThenMostRecent" &&
        row.sortType !== "userDefinedCustomOrder") ||
        !timestamp.safeParse(row.lastModifiedDateTime).success)) invalid();
  }
  if (op === "teams.sectionItems") {
    if ((row["@odata.type"] !== undefined && row["@odata.type"] !== "#microsoft.graph.teamworkSectionItem") ||
        typeof row.itemType !== "string" || !["chat", "channel", "meeting", "community"].includes(row.itemType) ||
        !timestamp.safeParse(row.createdDateTime).success || !timestamp.safeParse(row.lastModifiedDateTime).success) invalid();
    return;
  }
  if (op === "teams.channelTags" || op === "teams.channelTag") {
    if (row.tagType !== "standard" || typeof row.memberCount !== "number" ||
        !Number.isSafeInteger(row.memberCount) || row.memberCount < 0) invalid();
  }
  if (op === "teams.participantStatus") {
    for (const value of [row.activity, row.availability]) {
      if (value !== null && (typeof value !== "string" || !/^[a-zA-Z]{1,64}$/.test(value))) invalid();
    }
    return;
  }
  if (op === "teams.participantTeams" && (typeof row.tenantId !== "string" ||
      !identifiers.guid.safeParse(row.tenantId).success || row.tenantId.toLowerCase() !== tid?.toLowerCase())) invalid();
  if (op === "teams.userChat") {
    if (typeof row.chatType !== "string" || !["oneOnOne", "group", "meeting"].includes(row.chatType) ||
        !timestamp.safeParse(row.createdDateTime).success || !timestamp.safeParse(row.lastUpdatedDateTime).success) invalid();
    return;
  }
  if (op === "teams.userMessages") {
    if (row.channelIdentity != null || row.replyToId != null || typeof row.messageType !== "string" ||
        !/^[a-zA-Z]{1,64}$/.test(row.messageType) || !timestamp.safeParse(row.createdDateTime).success ||
        !timestamp.safeParse(row.lastModifiedDateTime).success || !timestamp.safeParse(row.deletedDateTime).success) invalid();
    return;
  }
  if (op === "teams.myLocale") {
    if (row.id !== "userTeamwork" || typeof row.locale !== "string" ||
        !/^[a-z]{2,3}(?:-[a-z0-9]{2,8}){0,3}$/i.test(row.locale)) invalid();
    return;
  }
  // Names are untrusted display text. A shared channel association is not a
  // direct membership and these rows must never issue directory references.
  const name = row.displayName;
  if (name !== null || op === "teams.associatedTeams") {
    if (typeof name !== "string" || name.length > 256 || /[\p{Cc}]/u.test(name)) invalid();
    plain(name, true);
  }
  if (["teams.myChatMembers", "teams.member", "teams.userChatMember", "teams.accessMember"].includes(op) && (!Array.isArray(row.roles) ||
      row.roles.some(role => role !== "owner" && role !== "guest" && role !== "member"))) invalid();
}

const timestamp = z.iso.datetime({ offset: true }).nullable();
export function checkHostedType(row: unknown) {
  if (!object(row) || row.contentType != null || row.contentBytes != null) invalid();
}

export function teamsMessage(row: unknown, op: string) {
  const inChat = op === "teams.chatMessage" || op === "teams.myChatMessage" || op === "teams.userMessage";
  if (!object(row) || row.messageType !== "message" || row.deletedDateTime !== null || row.eventDetail != null ||
      row.policyViolation != null || (inChat ? row.channelIdentity != null : row.chatId != null) ||
      (op !== "teams.reply" && row.replyToId != null) || !object(row.body) ||
      !timestamp.safeParse(row.createdDateTime).success || !timestamp.safeParse(row.lastModifiedDateTime).success ||
      !Array.isArray(row.mentions) || !Array.isArray(row.attachments)) invalid();
  const { content, contentType } = row.body;
  if (typeof content !== "string" || !content.isWellFormed() || (contentType !== "html" && contentType !== "text")) invalid();
  if (content.length > 65536 || new TextEncoder().encode(content).length > 65536 ||
      row.mentions.length > 100 || row.attachments.length > 100) throw new GraphError("too_large");
  const text = plain(contentType === "html" ? fragment(content) : content, true);
  const mentions = row.mentions.map(m => {
    if (!object(m)) invalid();
    return { mentionText: plain(m.mentionText) };
  });
  const attachments = row.attachments.map(a => {
    if (!object(a) || (a.contentType !== null && (typeof a.contentType !== "string" ||
        !/^[a-z0-9.+_-]{1,100}(?:\/[a-z0-9.+_-]{1,100})?$/i.test(a.contentType)))) invalid();
    return { name: a.name === null ? null : plain(a.name), contentType: a.contentType };
  });
  return { id: row.id, text, createdDateTime: row.createdDateTime, lastModifiedDateTime: row.lastModifiedDateTime,
    mentions, attachments };
}

// A teamworkTagMember is not an aadUserConversationMember. Both IDs are
// nullable in the schema. Require positive evidence before issuing a handle.
export function tagUser(row: unknown, tid: string) {
  if (!object(row) || (row["@odata.type"] !== undefined && row["@odata.type"] !== "#microsoft.graph.teamworkTagMember") ||
      row["@removed"] !== undefined || typeof row.userId !== "string" || !identifiers.guid.safeParse(row.userId).success ||
      typeof row.tenantId !== "string" || !identifiers.guid.safeParse(row.tenantId).success ||
      row.tenantId.toLowerCase() !== tid.toLowerCase()) invalid();
  return createHash("sha256").update(JSON.stringify([tid.toLowerCase(), row.userId.toLowerCase()])).digest("base64url");
}

// Membership is evidence for issuing a same-tenant person reference at this
// instant. Later directory reads are independently authorized and never
// infer that the person still belongs to the original chat.
export function tenantParticipant(row: unknown, tid: string | undefined) {
  if (!object(row) || row["@removed"] !== undefined || row["@odata.type"] !== "#microsoft.graph.aadUserConversationMember" ||
      typeof row.tenantId !== "string" || !identifiers.guid.safeParse(row.tenantId).success ||
      row.tenantId.toLowerCase() !== tid?.toLowerCase() || !identifiers.guid.safeParse(row.userId).success) invalid();
}
