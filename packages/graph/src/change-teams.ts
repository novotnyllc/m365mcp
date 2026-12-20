import { effectReceipt, receiptRevision } from "./effect-receipt.ts";
import { createHash } from "node:crypto";
import { z } from "zod";
import { parseUniqueJSON } from "@m365mcp/broker/src/body.ts";
import type { EffectOutcome, EffectPlan, EffectReview } from "./effects.ts";
import { GraphError, object } from "./mail.ts";
import { identifiers } from "./projection.ts";
import { reads } from "./reads/teams.ts";
import { referenceExample, referencePattern, type Consumes } from "./references.ts";
import { backoff, graphObject, type GraphGrant, type MailReader } from "./transport.ts";

const chat = "/chats/{chat-id}";
const team = "/teams/{team-id}";
const channel = team + "/channels/{channel-id}";
const messages = channel + "/messages";
const replies = messages + "/{chatMessage-id}/replies";
const chatMessages = chat + "/messages";
const post = messages + "/{chatMessage-id}";
const reply = replies + "/{chatMessage-id1}";
const chatMessage = chatMessages + "/{chatMessage-id}";
const reaction = "teams.team.channels.channel.messages.chatMessage";
const chatSend = "ChatMessage.Send";
const channelSend = "ChannelMessage.Send";
type Source = "chat" | "channel" | "chatMessage" | "post" | "reply";
type Action = "post" | "reply" | "mention" | "quote" | "react" | "unreact" | "forward" | "hide" | "unhide" | "unread";

function route(source: Source, action: Action, path: string, operationId: string, documentation: string) {
  const chatSource = source === "chat" || source === "chatMessage";
  return { source, action, path, operationId, documentation, chatSource,
    visibility: action === "hide" || action === "unhide",
    scope: action === "hide" || action === "unhide" || action === "unread" ? "Chat.ReadWrite" : chatSource || action === "forward" ? chatSend : channelSend };
}
function react(source: "chatMessage" | "post" | "reply", remove: boolean) {
  const name = remove ? "unsetReaction" : "setReaction";
  const path = { chatMessage, post, reply }[source];
  const parent = { chatMessage: "chats.chat.messages.chatMessage", post: reaction,
    reply: reaction + ".replies.chatMessage" }[source];
  return route(source, remove ? "unreact" : "react", path + "/" + name, parent + "." + name, "chatmessage-" + name.toLowerCase());
}
const routes = {
  markUnreadAfter: route("chatMessage", "unread", chat + "/markChatUnreadForUser",
    "chats.chat.markChatUnreadForUser", "chat-markchatunreadforuser"),
  hideChat: route("chat", "hide", chat + "/hideForUser", "chats.chat.hideForUser", "chat-hideforuser"),
  unhideChat: route("chat", "unhide", chat + "/unhideForUser", "chats.chat.unhideForUser", "chat-unhideforuser"),
  postChat: route("chat", "post", chatMessages, "chats.CreateMessages", "chat-post-messages"),
  postChannel: route("channel", "post", messages, "teams.channels.CreateMessages", "channel-post-messages"),
  replyChannel: route("post", "reply", replies, "teams.channels.messages.CreateReplies", "chatmessage-post-replies"),
  quoteChat: route("chatMessage", "quote", chatMessages + "/replyWithQuote", "chats.chat.messages.replyWithQuote", "chatmessage-replywithquote"),
  mentionChat: route("chat", "mention", chatMessages, "chats.CreateMessages", "chat-post-messages"),
  mentionChannel: route("channel", "mention", messages, "teams.channels.CreateMessages", "channel-post-messages"),
  mentionReply: route("post", "mention", replies, "teams.channels.messages.CreateReplies", "chatmessage-post-replies"),
  reactChat: react("chatMessage", false), reactPost: react("post", false), reactReply: react("reply", false),
  unreactChat: react("chatMessage", true), unreactPost: react("post", true), unreactReply: react("reply", true),
  forwardChat: route("chatMessage", "forward", chatMessages + "/forwardToChat", "chats.chat.messages.forwardToChat", "chatmessage-forwardtochat"),
  forwardPost: route("post", "forward", messages + "/forwardToChat", "teams.team.channels.channel.messages.forwardToChat", "chatmessage-forwardtochat"),
  forwardReply: route("reply", "forward", replies + "/forwardToChat", reaction + ".replies.forwardToChat", "chatmessage-forwardtochat"),
};
type Route = ReturnType<typeof route>;
export type TeamsChangeSpec = { teamsAction: keyof typeof routes };

const copy: Record<keyof typeof routes, [string, string, string]> = {
  markUnreadAfter: ["Mark messages after this one unread for me", "Marcar como no leídos los mensajes posteriores a este", "このメッセージより後を自分のチャットで未読にする"],
  hideChat: ["Hide this chat for me", "Ocultar este chat para mí", "自分の一覧でこのチャットを非表示にする"],
  unhideChat: ["Unhide this chat for me", "Volver a mostrar este chat para mí", "自分の一覧にこのチャットを再表示する"],
  postChat: ["Send a message to this chat", "Enviar mensaje al chat", "チャットに送信"],
  postChannel: ["Publish a post in this channel", "Publicar en el canal", "チャネルに投稿"],
  replyChannel: ["Reply to this channel post", "Responder a la publicación", "チャネル投稿に返信"],
  quoteChat: ["Quote a message in this chat", "Citar un mensaje del chat", "チャットで引用返信"],
  mentionChat: ["Send a chat message and mention one participant", "Mencionar a un participante en el chat", "チャットで参加者にメンション"],
  mentionChannel: ["Publish a channel post and mention one member", "Mencionar a un miembro en el canal", "チャネルでメンバーにメンション"],
  mentionReply: ["Reply to a channel post and mention one member", "Responder y mencionar a un miembro", "返信でメンバーにメンション"],
  reactChat: ["React to this chat message", "Reaccionar al mensaje", "チャットにリアクション"],
  reactPost: ["React to this channel post", "Reaccionar a la publicación", "投稿にリアクション"],
  reactReply: ["React to this channel reply", "Reaccionar a la respuesta", "返信にリアクション"],
  unreactChat: ["Remove your reaction from this chat message", "Quitar reacción del mensaje", "チャットのリアクションを削除"],
  unreactPost: ["Remove your reaction from this channel post", "Quitar reacción de la publicación", "投稿のリアクションを削除"],
  unreactReply: ["Remove your reaction from this channel reply", "Quitar reacción de la respuesta", "返信のリアクションを削除"],
  forwardChat: ["Forward this chat message to another chat", "Reenviar a otro chat", "別のチャットに転送"],
  forwardPost: ["Forward this channel post to a chat", "Reenviar la publicación a un chat", "投稿をチャットに転送"],
  forwardReply: ["Forward this channel reply to a chat", "Reenviar la respuesta a un chat", "返信をチャットに転送"],
};

function check(value: unknown): asserts value {
  if (!value) throw new GraphError("unavailable");
}
function hash(value: unknown) {
  return createHash("sha256").update(JSON.stringify(value)).digest("base64url");
}
const tokens = {
  "team-id": "teamId", "channel-id": "channelId", "chat-id": "chatId",
  "chatMessage-id": "messageId", "chatMessage-id1": "replyId", "conversationMember-id": "mentionId",
};
const grammars: Record<string, z.ZodType<string>> = {
  teamId: identifiers.guid, channelId: identifiers.teamsChannelId, chatId: identifiers.teamsChatId,
  targetChatId: identifiers.teamsChatId, messageId: identifiers.id, replyId: identifiers.id, mentionId: identifiers.id,
};
function bindings(path: string, destination = false) {
  return Object.fromEntries(Object.entries(tokens).filter(([name]) => path.includes("{" + name + "}"))
    .map(([name, key]) => [name, destination && key === "chatId" ? "targetChatId" : key]));
}
function url(version: string, path: string, ids: Record<string, string>, values: Record<string, unknown>) {
  const resolved = path.replace(/\{([\w-]+)\}/g, (_, name: string) => {
    const key = ids[name];
    check(key && typeof values[key] === "string" && grammars[key]?.safeParse(values[key]).success);
    return encodeURIComponent(values[key]);
  });
  return new URL("https://graph.microsoft.com/" + version + resolved);
}
function consumers({ source, action, chatSource }: Route): Consumes {
  const teamId = { kind: "teams.team", from: ["teams.joined"] };
  const channelId = { kind: "teams.channel", from: ["teams.channels"], parents: ["teamId"] };
  const chatId = { kind: "teams.chat", from: ["teams.chats"] };
  const messageId = chatSource ? { kind: "teams.chatMessage", from: ["teams.chatMessages"], parents: ["chatId"] }
    : { kind: "teams.post", from: ["teams.posts"], parents: ["teamId", "channelId"] };
  const replyId = { kind: "teams.reply", from: ["teams.replies"], parents: ["teamId", "channelId", "messageId"] };
  const mentionId = chatSource ? { kind: "teams.chatMember", from: ["teams.chatMembers"], parents: ["chatId"] }
    : { kind: "teams.channelMember", from: ["teams.channelMembers"], parents: ["teamId", "channelId"] };
  return { ...(chatSource ? { chatId } : { teamId, channelId }),
    ...(source !== "chat" && source !== "channel" && { messageId }),
    ...(source === "reply" && { replyId }), ...(action === "mention" && { mentionId }) };
}

function inspectRoutes(op: string, r: Route) {
  function get(path: string, operationId: string, documentation: string, scope: string, fields: string,
    select = false, destination = false) {
    return {
      version: "v1.0" as const, path, operationId, documentation, scope, method: "GET" as const,
      target: path.startsWith("/chats/") ? "chats" : "teams", authority: op, effect: "read" as const,
      role: "preflight" as const, consumer: r.operationId, paging: path.endsWith("/members") ? "page" : "single",
      projection: JSON.stringify(fields.split(",")),
      preconditions: JSON.stringify({ ids: bindings(path, destination), select, destination, requireComplete: true }),
    };
  }
  function conversation(destination: boolean) {
    return [
      get(chat, "chats.chat.GetChat", "chat-get", "Chat.ReadBasic",
        r.action === "unread" ? "id,chatType,topic,isHiddenForAllMembers,viewpoint.isHidden,viewpoint.lastMessageReadDateTime" :
        r.visibility ? "id,chatType,topic,viewpoint.isHidden" : "id,chatType,topic", false, destination),
      get(chat + "/members", "chats.ListMembers", "chat-list-members", "Chat.ReadBasic", "@odata.type,userId,tenantId,displayName", false, destination),
    ];
  }
  const list = r.chatSource ? conversation(false) : [
    get(team, "teams.team.GetTeam", "team-get", "Team.ReadBasic.All", "id,displayName,isArchived", true),
    get(channel, "teams.GetChannels", "channel-get", "Channel.ReadBasic.All", "id,displayName,membershipType,isArchived", true),
  ];
  const fields = r.action === "unread"
    ? "id,chatId,channelIdentity,replyToId,messageType,deletedDateTime,createdDateTime,policyViolation,eventDetail"
    : "id,chatId,channelIdentity,replyToId,messageType,deletedDateTime,lastModifiedDateTime,etag," +
    "body,from,subject,summary,attachments,mentions,onBehalfOf,policyViolation,eventDetail,hostedContents";
  if (r.source === "chatMessage") list.push(get(chatMessage, "chats.GetMessages", "chatmessage-get", "Chat.Read", fields));
  if (r.source === "post" || r.source === "reply") list.push(get(r.source === "post" ? post : reply,
    r.source === "post" ? "teams.channels.GetMessages" : "teams.channels.messages.GetReplies",
    "chatmessage-get", "ChannelMessage.Read.All", fields));
  if (r.action === "mention") list.push(get((r.chatSource ? chat : channel) + "/members/{conversationMember-id}",
    r.chatSource ? "chats.GetMembers" : "teams.channels.GetMembers", r.chatSource ? "chat-get-members" : "channel-get-members",
    r.chatSource ? "Chat.ReadBasic" : "ChannelMember.Read.All", "@odata.type,id,userId,tenantId,displayName"));
  if (r.action === "forward") list.push(...conversation(true));
  return Object.freeze(list.map((item, i) => Object.freeze({ ...item, id: op + ".preflight" + (i ? i + 1 : "") })));
}

const plain = z.string().min(1).max(1500).regex(/^[^\p{Cc}\p{Cs}\p{Cf}]+$/u).refine(s => !!s.trim());
// The documented quote wrapper shows literal text only. Do not approve text
// that would need an unverified HTML transformation to match the receipt.
const quoteReply = plain.regex(/^[^&<>]+$/u).describe("Reply text without &, < or >.");
const emojis = z.enum(["👍", "❤️", "💘", "😂", "😮", "😢", "😡"]);
function safe(value: unknown) {
  const parsed = plain.safeParse(value);
  check(parsed.success);
  return parsed.data;
}
function user(value: unknown) {
  check(object(value) && value["@odata.type"] === "#microsoft.graph.aadUserConversationMember" &&
    identifiers.guid.safeParse(value.userId).success && identifiers.guid.safeParse(value.tenantId).success);
  return { id: String(value.userId), tenant: String(value.tenantId), name: safe(value.displayName) };
}
function html(text: string) {
  return text.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;");
}
type Snapshot = Record<string, unknown>;
type Quote = { text: string; authorId: string; author: string; tenant: string };
type VerifyCreated = (row: Snapshot) => void;

// Graph also supports an omitted timestamp, which marks a moving last
// message. Only approve an exact position from one selected message.
function unreadPosition(value: unknown) {
  check(typeof value === "string" && z.iso.datetime().safeParse(value).success &&
    /T\d{2}:\d{2}:\d{2}(?:\.\d{1,3})?Z$/.test(value) && Number.isFinite(Date.parse(value)));
  return value;
}

function unreadPreview(ids: Snapshot, snapshots: Snapshot[], grant: GraphGrant) {
  const [current, members, selected] = snapshots;
  check(snapshots.length === 3 && current && members && selected &&
    snapshots.every(row => !Object.hasOwn(row, "@odata.nextLink") && !Object.hasOwn(row, "@removed")));
  check(current.id === ids.chatId && (current.chatType === "oneOnOne" || current.chatType === "group" || current.chatType === "meeting") &&
    object(current.viewpoint) && current.viewpoint.isHidden === false &&
    (current.isHiddenForAllMembers === undefined || current.isHiddenForAllMembers === false));
  const { oid, tid } = grant.identity;
  const value = members.value;
  check(Array.isArray(value) && value.length > 0 && value.length <= 10 &&
    value.every(row => object(row) && !Object.hasOwn(row, "@removed")));
  const roster = value.map(user).sort((a, b) => a.id.localeCompare(b.id));
  check(roster.some(person => person.id === oid && person.tenant === tid) &&
    new Set(roster.map(person => person.id.toLowerCase())).size === roster.length);
  check(selected.id === ids.messageId && selected.chatId === ids.chatId && selected.channelIdentity == null &&
    selected.replyToId === null && selected.messageType === "message" && selected.deletedDateTime === null &&
    selected.eventDetail == null && selected.policyViolation == null);
  const currentRead = unreadPosition(current.viewpoint.lastMessageReadDateTime);
  const position = unreadPosition(selected.createdDateTime);
  check(Date.parse(position) < Date.parse(currentRead) && Date.parse(currentRead) <= Date.now());
  const fields: { label: string; value: string }[] = [];
  const show = (label: string, value: unknown) => fields.push({ label, value: JSON.stringify(value) });
  const name = (input: unknown) => {
    const text = safe(input);
    check(!/[<>\\]|\/\/|(?:https?|mailto|javascript|data|file|ftp|msteams):|www\.|(?:authkey|access_token|token|code|sig|signature)\s*=/i.test(text.normalize("NFKC")));
    return text;
  };
  show("Chat", { type: current.chatType, topic: current.topic == null ? null : name(current.topic) });
  show("Participants", roster.map(person => name(person.name)));
  show("Current read position (UTC)", currentRead);
  show("Mark messages after this time unread (UTC)", position);
  show("Concurrency", "Your read position can change after the last check. There is no atomic version check.");
  return {
    fields, payload: { user: { id: oid, tenantId: tid }, lastMessageReadDateTime: position },
    target: hash(["chats", ids.chatId]), quoteTenant: undefined, roster: hash(roster),
    verifyCreated: () => { throw new GraphError("unavailable"); },
  };
}

function preview(r: Route, ids: Snapshot, args: Snapshot, snapshots: Snapshot[], grant: GraphGrant) {
  if (r.action === "unread") return unreadPreview(ids, snapshots, grant);
  const fields: { label: string; value: string }[] = [];
  const show = (label: string, value: unknown) => fields.push({ label, value: JSON.stringify(value) });
  const forward = r.action === "forward";
  const sourceLabel = forward ? "Source" : "Destination";
  const { oid, tid } = grant.identity;
  let quote: Quote | undefined;
  let mentionTenant: string | undefined;
  function take() {
    const current = snapshots.shift();
    check(current && !Object.hasOwn(current, "@odata.nextLink"));
    return current;
  }
  function participants(chatId: unknown, label: string) {
    const current = take();
    check(current.id === chatId && ["oneOnOne", "group", "meeting"].includes(safe(current.chatType)));
    show(label, { chat: chatId, type: current.chatType, topic: current.topic == null ? null : safe(current.topic) });
    if (r.visibility) {
      check(object(current.viewpoint) && current.viewpoint.isHidden === (r.action === "unhide"));
      show("Visibility", current.viewpoint.isHidden ? "hidden" : "visible");
    }
    const { value } = take();
    check(Array.isArray(value) && value.length > 0 && value.length <= 10);
    const roster = value.map(user).sort((a, b) => a.id.localeCompare(b.id));
    check(roster.some(person => person.id === grant.identity.oid && person.tenant === grant.identity.tid));
    check(new Set(roster.map(person => person.id.toLowerCase())).size === roster.length);
    show("Participants", roster);
    return roster;
  }
  let roster: ReturnType<typeof user>[] = [];
  if (r.chatSource) roster = participants(ids.chatId, sourceLabel);
  else {
    const t = take(), c = take();
    check(t.id === ids.teamId && c.id === ids.channelId && t.isArchived === false && c.isArchived === false);
    check(["standard", "private", "shared"].includes(safe(c.membershipType)));
    show(sourceLabel, { team: safe(t.displayName), teamId: t.id, channel: safe(c.displayName), channelId: c.id, type: c.membershipType });
    show("Audience", c.membershipType === "shared" ? "Direct and indirect members, including people from other organizations."
      : c.membershipType === "private" ? "Members of this private channel." : "All members of this team.");
  }
  if (ids.messageId) {
    const m = take();
    check(m.id === (ids.replyId ?? ids.messageId) && m.messageType === "message" && m.deletedDateTime === null);
    if (r.chatSource) check(m.chatId === ids.chatId && m.channelIdentity == null && m.replyToId === null);
    else check(m.chatId == null && object(m.channelIdentity) && m.channelIdentity.channelId === ids.channelId &&
      m.channelIdentity.teamId === ids.teamId && m.replyToId === (ids.replyId ? ids.messageId : null));
    check(object(m.body) && m.body.contentType === "text" && object(m.from) && object(m.from.user) &&
      identifiers.guid.safeParse(m.from.user.id).success && m.from.user.userIdentityType === "aadUser" &&
      m.from.application == null && m.from.device == null && m.onBehalfOf == null && m.policyViolation == null &&
      m.eventDetail == null && (m.hostedContents == null || Array.isArray(m.hostedContents) && !m.hostedContents.length) &&
      Array.isArray(m.attachments) && !m.attachments.length && Array.isArray(m.mentions) && !m.mentions.length);
    if (r.action === "quote") {
      const sender = aadUser(m.from);
      // The roster has already been checked for valid tenant and user IDs.
      // Bind both to the source without inferring a tenant from the chat.
      const author = roster.find(person => person.id === sender.id && person.tenant === sender.tenantId);
      check(author && author.tenant !== "00000000-0000-0000-0000-000000000000");
      quote = { text: safe(m.body.content), authorId: author.id, author: safe(sender.displayName), tenant: author.tenant };
    }
    show("Message", { id: m.id, parent: m.replyToId, author: safe(m.from.user.displayName),
      authorId: m.from.user.id, ...(quote && { authorTenant: quote.tenant }),
      modified: safe(m.lastModifiedDateTime), version: safe(m.etag),
      subject: m.subject == null ? null : safe(m.subject), summary: m.summary == null ? null : safe(m.summary),
      text: safe(m.body.content) });
  }
  function body() {
    if (r.visibility) return { user: { id: grant.identity.oid, tenantId: grant.identity.tid } };
    if (forward) {
      check(ids.targetChatId !== ids.chatId);
      participants(ids.targetChatId, "Destination");
      return { targetChatIds: [ids.targetChatId], messageIds: [ids.replyId ?? ids.messageId] };
    }
    if (args.reactionType) {
      show("Reaction", args.reactionType);
      return { reactionType: args.reactionType };
    }
    const text = safe(args.text);
    show("New text", text);
    if (ids.mentionId) {
      const member = take();
      check(member.id === ids.mentionId);
      const person = user(member);
      if (r.chatSource) check(roster.some(item => JSON.stringify(item) === JSON.stringify(person)));
      mentionTenant = person.tenant;
      show("Mention", person);
      return { body: { contentType: "html", content: html(text) + ' <at id="0">' + html(person.name) + "</at>" },
        mentions: [{ id: 0, mentionText: person.name, mentioned: { user: {
          displayName: person.name, id: person.id, userIdentityType: "aadUser",
        } } }] };
    }
    const message = { body: { contentType: "text", content: text } };
    return r.action === "quote" ? { messageIds: [ids.messageId], replyMessage: message } : message;
  }
  const payload = body();
  check(!snapshots.length);
  show("Concurrency", r.visibility ? "The chat or its visibility can change after the last check. There is no atomic version check."
    : "Teams can change the message or audience after the last check. This action has no atomic version check.");
  const target = ids.targetChatId ?? ids.chatId;
  // Keep the receipt comparison bound to the same private snapshot and payload
  // as the single request. The caller only receives a clone of the review.
  const verifyCreated: VerifyCreated = row => {
    check(receiptUser(row.from, tid).id === oid);
    checkCreated(row, ids, payload, quote, mentionTenant);
  };
  return { fields, payload, verifyCreated, quoteTenant: quote?.tenant, roster: undefined,
    target: hash(target ? ["chats", target] : ["teams", ids.teamId, "channels", ids.channelId]) };
}

function wire(url: URL, bearer: string, controller: AbortController, body?: string) {
  return new Request(url, { method: body ? "POST" : "GET", body, redirect: "manual",
    signal: AbortSignal.any([controller.signal, AbortSignal.timeout(12_000)]),
    headers: { Authorization: "Bearer " + bearer, Accept: "application/json", ...(body && { "Content-Type": "application/json" }) } });
}
async function send(request: Request, throttle: (time: number) => void) {
  const response = await fetch(request);
  if ([429, 503].includes(response.status)) throttle(backoff(response.headers.get("Retry-After"), 0));
  return response;
}

function aadUser(value: unknown) {
  check(object(value) && object(value.user) && value.user.userIdentityType === "aadUser" &&
    Object.entries(value).every(([key, item]) => key === "user" || key === "@odata.type" || item === null));
  return value.user;
}

function receiptUser(value: unknown, tenant: string) {
  const person = aadUser(value);
  check(identifiers.guid.safeParse(tenant).success && person.tenantId === tenant);
  return person;
}

// replyWithQuote wraps the reply in HTML and supplies a messageReference.
// The wrapper, reference, original preview and sender must all agree. No
// fuzzy matching of truncated previews, rewritten text or extra attachments.
function checkQuote(row: Snapshot, id: unknown, payload: Snapshot, quote: Quote) {
  check(Array.isArray(payload.messageIds) && payload.messageIds.length === 1 && payload.messageIds[0] === id &&
    object(payload.replyMessage) && object(payload.replyMessage.body) && payload.replyMessage.body.contentType === "text");
  const text = safe(payload.replyMessage.body.content);
  check(object(row.body) && row.body.contentType === "html" && html(text) === text &&
    row.body.content === '<p></p>\n<attachment id="' + id + '"></attachment>\n' + text + '\n<p></p>');
  check(Array.isArray(row.attachments) && row.attachments.length === 1);
  const item = row.attachments[0];
  check(object(item) && item.id === id && item.contentType === "messageReference" && item.contentUrl == null &&
    item.thumbnailUrl == null && item.teamsAppId == null && item.name == null && typeof item.content === "string");
  const reference = parseUniqueJSON(item.content);
  check(object(reference) && reference.messageId === id && reference.messagePreview === quote.text &&
    Object.keys(reference).every(key => ["messageId", "messagePreview", "messageSender"].includes(key)));
  const sender = receiptUser(reference.messageSender, quote.tenant);
  check(sender.id === quote.authorId && sender.displayName === quote.author);
}

function checkCreated(row: Snapshot, ids: Snapshot, payload: Snapshot, quote?: Quote, mentionTenant?: string) {
  check(identifiers.id.safeParse(row.id).success && row.id !== ids.messageId && row.messageType === "message" &&
    row.deletedDateTime === null && row.lastEditedDateTime == null && row.subject == null && row.summary == null &&
    (row.importance === undefined || row.importance === "normal") && row.onBehalfOf == null && row.policyViolation == null &&
    row.eventDetail == null && (row.hostedContents == null || Array.isArray(row.hostedContents) && !row.hostedContents.length) &&
    !Object.keys(row).some(key => key.endsWith("@odata.nextLink") || key.endsWith("@odata.deltaLink")) &&
    Array.isArray(row.mentions) && row.mentions.length === (mentionTenant ? 1 : 0));
  if (ids.chatId) {
    check(row.chatId === ids.chatId && row.channelIdentity === null && row.replyToId === null);
  } else {
    check(row.chatId === null && object(row.channelIdentity) && row.channelIdentity.teamId === ids.teamId &&
      row.channelIdentity.channelId === ids.channelId && row.replyToId === (ids.messageId ?? null));
  }
  if (quote) return checkQuote(row, ids.messageId, payload, quote);
  check(Array.isArray(row.attachments) && !row.attachments.length && object(row.body) && object(payload.body) &&
    row.body.contentType === payload.body.contentType && row.body.content === payload.body.content);
  if (mentionTenant) {
    const actual = row.mentions[0];
    check(Array.isArray(payload.mentions) && payload.mentions.length === 1);
    const expected = payload.mentions[0];
    check(object(actual) && object(expected) && actual.id === expected.id && actual.mentionText === expected.mentionText);
    const person = receiptUser(actual.mentioned, mentionTenant), selected = aadUser(expected.mentioned);
    check(person.id === selected.id && person.displayName === selected.displayName);
  }
}

async function outcome(response: Response, url: string, status: number, verifyCreated: VerifyCreated): Promise<EffectOutcome> {
  const receipt = await effectReceipt(response, url, status);
  if (receipt) return receipt;
  if (status === 200) {
    // forwardToChatResult identifies neither the source nor the actor. The
    // approved action does not authorize reading the new destination message.
    void response.body?.cancel().catch(() => {});
    return { status: "Unknown" };
  }
  check(status === 201);
  verifyCreated(await graphObject(response, status));
  return { status: "Completed" };
}

function compile(teamsAction: TeamsChangeSpec["teamsAction"]) {
  const r = routes[teamsAction];
  const op = "teams." + teamsAction;
  const [en, es, ja] = copy[teamsAction];
  const forward = r.action === "forward";
  const reactionAction = r.action === "react" || r.action === "unreact";
  const personal = r.visibility || r.action === "unread";
  const status = forward ? 200 : reactionAction || personal ? 204 : 201;
  const version = forward ? "beta" as const : "v1.0" as const;
  const target = r.chatSource ? "chats" : "teams";
  const consumes = consumers(r);
  const destination = forward ? { targetChatId: { kind: "teams.chat", from: ["teams.chats"] } } : undefined;
  const shape: Record<string, z.ZodType> = {};
  const example: Record<string, string> = {};
  const requires = new Set<string>();
  for (const [key, rule] of Object.entries({ ...consumes, ...destination })) {
    shape[key] = z.string().regex(referencePattern).describe("Reference from " + rule.from.join(" or "));
    example[key] = referenceExample;
    rule.from.forEach(name => requires.add(name));
  }
  if (r.chatSource || forward) requires.add("teams.chatMembers");
  if (forward || r.action === "quote" || teamsAction === "mentionChat") requires.add("teams.postChat");
  if (teamsAction === "mentionChannel") requires.add("teams.postChannel");
  if (teamsAction === "mentionReply") requires.add("teams.replyChannel");
  if (reactionAction) {
    shape.reactionType = emojis;
    example.reactionType = "👍";
  } else if (!forward && !personal) {
    shape.text = r.action === "quote" ? quoteReply : plain;
    example.text = "Thanks for the update.";
  }
  const fields = forward || personal ? [] : reactionAction ? ["reactionType"] : r.action === "mention" ? ["text", "mentionId"] : ["text"];
  const schema = z.strictObject(shape);
  const args = z.toJSONSchema(schema);
  const params = Object.keys(shape).map(key => key + ":string").join(",");
  const result = "{intentId:string,status:string,approvalUrl?:string,guidance?:string}";
  const operation = Object.freeze({
    op, right: op, effect: "write" as const, topic: r.chatSource ? "teams.chats" : "teams.channels", source: "Teams",
    label: Object.freeze({ en, es, ja }), terms: [en, es, ja].join(" "), example, args, result,
    signature: op + "(" + params + ") -> " + result,
  });
  const preflights = inspectRoutes(op, r);
  const ids = bindings(r.path);
  const requiresRights = Object.freeze([...requires]);
  const transport = Object.freeze({
    id: op, authority: op, target, version, path: r.path, method: "POST" as const, operationId: r.operationId,
    documentation: r.documentation, scope: r.scope, paging: "single", effect: "write" as const, role: "change" as const,
    projection: JSON.stringify(status !== 201 ? {}
      : ["id", "chatId", "channelIdentity", "replyToId", "from", "body", "mentions", "attachments", "messageType",
        "deletedDateTime", "lastEditedDateTime", "subject", "summary", "importance", "onBehalfOf", "policyViolation",
        "eventDetail", "hostedContents"]),
    preconditions: JSON.stringify({ guard: "teams", teamsAction, args, ids, consumes, destination, fields, status,
      ...(status === 204 && { receiptRevision }),
      ...(r.action === "unread" && { viewer: "self", requireHidden: false, lastMessageReadDateTime: "earlierSelectedMessage.createdDateTime" }),
      ...(r.visibility && { viewer: "self", requireHidden: r.action === "unhide" }), requiresRights, preflights }),
  });
  const guidance = Object.freeze(r.action === "unread" ? {
    consequence: "Move your read position back to the selected message’s creation time. Later messages will be marked unread for you. Do not rely on this to retract read receipts.",
    changed: "Check your current read position and the selected message in Teams before requesting fresh approval.",
    reconcile: "Check your unread marker in Teams. Microsoft’s empty response cannot confirm the resulting position. Do not retry while the outcome is uncertain.",
  } : r.visibility ? {
    consequence: r.action === "hide" ? "Hide this chat from your chat list. New activity can make it visible again."
      : "Show this chat in your chat list again.",
    changed: "Check the chat and its current visibility in Teams before requesting fresh approval.",
    reconcile: "Check your chat list in Teams. Do not repeat this action while its outcome is uncertain.",
  } : {
    consequence: en + ". People with access to the destination may see this and receive notifications." +
      (forward ? " The Microsoft receipt cannot confirm which message was forwarded, who sent it, or the exact content shown in the destination chat." : ""),
    changed: "Check the current conversation, message and audience in Teams before requesting fresh approval.",
    reconcile: forward
      ? "In Teams, check whether the exact text of the selected message appears under your name in the destination chat. Do not repeat the forward while its outcome is uncertain."
      : reactionAction ? "Check your reaction on the selected message in Teams. Do not repeat this action while its outcome is uncertain."
      : "Check the destination in Teams. Do not repeat this action while its outcome is uncertain.",
  });
  const limits = hash([1, transport, guidance, en]);
  const right = Object.freeze({ id: op, revision: "1", label: en, description: personal ? guidance.consequence : en +
    ". Review the conversation, audience and any selected message text before approval.",
    scopes: Object.freeze([r.scope]), effect: "write" as const, limits });
  return { r, schema, ids, consumes, destination, status, operation, preflights, transport, guidance, right, requiresRights };
}

// Input is only an action name. Every selector, permission, preflight and body
// shape comes from this closed table, including the destination of a forward.
export function defineTeamsChange(spec: TeamsChangeSpec) {
  check(Object.keys(spec).length === 1 && Object.hasOwn(spec, "teamsAction") &&
    typeof spec.teamsAction === "string" && Object.hasOwn(routes, spec.teamsAction));
  const { r, schema, ids, consumes, destination, status, operation, preflights, transport, guidance, right,
    requiresRights } = compile(spec.teamsAction);
  const prerequisite = requiresRights.map(name => {
    const existing = reads.find(read => read.right.id === name);
    if (existing) return existing.right;
    check(name === "teams.postChat" || name === "teams.postChannel" || name === "teams.replyChannel");
    return compile(name === "teams.postChat" ? "postChat" : name === "teams.postChannel" ? "postChannel" : "replyChannel").right;
  });

  function plan(grant: GraphGrant, input: unknown, reader: MailReader): EffectPlan {
    function authorize() {
      grant.recheck();
      for (const expected of [right, ...prerequisite]) {
        check(grant.rights.some(actual => actual.id === expected.id && actual.revision === expected.revision &&
          actual.effect === expected.effect && actual.limits === expected.limits &&
          actual.scopes.length === 1 && actual.scopes[0] === expected.scopes[0]));
      }
    }
    authorize();
    const parsed = schema.safeParse(input);
    if (!parsed.success) throw new GraphError("invalid_arguments");
    const args = parsed.data;
    const refs = Object.fromEntries(Object.keys(consumes).map(key => [key, args[key]]));
    let prepared = false;
    let state: { approved: string; url: URL; json: string; verifyCreated: VerifyCreated; recheck(): void } | undefined;
    async function review(): Promise<EffectReview> {
      authorize();
      check(!prepared);
      state = undefined;
      const source = await reader.resolveChange(grant, consumes, refs);
      authorize();
      const dest = destination && await reader.resolveChange(grant, destination, { targetChatId: args.targetChatId });
      const values = { ...source.args, ...dest?.args };
      function recheck() {
        authorize();
        source.recheck();
        dest?.recheck();
      }
      recheck();
      const snapshots: Snapshot[] = [];
      for (const pre of preflights) {
        const options = JSON.parse(pre.preconditions);
        const resource = url(pre.version, pre.path, options.ids, values);
        if (options.select) resource.searchParams.set("$select", JSON.parse(pre.projection).join(","));
        const current = await grant.dispatch(right.id, bearer => {
          recheck();
          const controller = new AbortController();
          const request = wire(resource, bearer, controller);
          return reader.prepareMail(grant, controller, async throttle => {
            recheck();
            return graphObject(await send(request, throttle), 200);
          });
        });
        recheck();
        snapshots.push(current);
      }
      const { fields, payload, target, verifyCreated, quoteTenant, roster } = preview(r, values, args, snapshots, grant);
      const review = { title: operation.label.en, fields, target,
        expiresAt: Math.min(source.expiresAt, dest?.expiresAt ?? Infinity),
        preconditions: { ids: values, payload, ...(roster && { roster }), ...(quoteTenant && { quoteTenant }), version: transport.version, operationId: transport.operationId } };
      state = { approved: JSON.stringify(review), url: url(transport.version, r.path, ids, values),
        json: JSON.stringify(payload), verifyCreated, recheck };
      return structuredClone(review);
    }
    function prepare(approved: EffectReview, bearer: string) {
      const current = state;
      state = undefined;
      check(!prepared && current && JSON.stringify(approved) === current.approved);
      prepared = true;
      current.recheck();
      const controller = new AbortController();
      const request = wire(current.url, bearer, controller, current.json);
      return reader.prepareMail(grant, controller, async (throttle): Promise<EffectOutcome> => {
        current.recheck();
        try {
          return await outcome(await send(request, throttle), request.url, status, current.verifyCreated);
        } catch {
          return { status: "Unknown" };
        }
      });
    }
    return { right: right.id, args: structuredClone(args), transportRevision: right.limits,
      lock: hash([r.path, refs, args.targetChatId]), review, prepare };
  }
  return Object.freeze({ right, operation, transport, guidance, preflights, requiresRights, plan, requiresProof: true });
}
