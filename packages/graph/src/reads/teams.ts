import { defineRead, type ReadContract } from "../contracts.ts";

const get = {
  revision: "1", source: "Teams", effect: "read", version: "v1.0", method: "GET", paging: "page",
} as const;
const joined = {
  target: "teams", args: { teamId: "guid" }, ids: { "team-id": "teamId" },
  consumes: { teamId: { kind: "teams.team", from: ["teams.joined"] } },
  example: { teamId: "00000000-0000-4000-8000-000000000001" },
} as const;
const channel = {
  target: "teams", args: { ...joined.args, channelId: "teamsChannelId" },
  ids: { ...joined.ids, "channel-id": "channelId" },
  consumes: {
    ...joined.consumes,
    channelId: { kind: "teams.channel", from: ["teams.channels", "teams.primaryChannel"], parents: ["teamId"] },
  },
  example: { ...joined.example, channelId: "19:example@thread.tacv2" },
} as const;
const chat = {
  target: "chats", args: { chatId: "teamsChatId" }, ids: { "chat-id": "chatId" },
  consumes: { chatId: { kind: "teams.chat", from: ["teams.chats"] } },
  example: { chatId: "19:example@thread.v2" },
} as const;
const sharedWith = {
  ...channel, args: { ...channel.args, sharedTeamId: "guid" },
  ids: { ...channel.ids, "sharedWithChannelTeamInfo-id": "sharedTeamId" },
  consumes: { ...channel.consumes, sharedTeamId: {
    kind: "teams.sharedTeam", from: ["teams.sharedWith"], parents: ["teamId", "channelId"],
  } },
  example: { ...channel.example, sharedTeamId: "00000000-0000-4000-8000-000000000002" },
} as const;
const chatMessage = {
  ...chat, args: { ...chat.args, messageId: "id" }, ids: { ...chat.ids, "chatMessage-id": "messageId" },
  consumes: { ...chat.consumes, messageId: { kind: "teams.chatMessage", from: ["teams.chatMessages"], parents: ["chatId"] } },
  example: { ...chat.example, messageId: "1610000000000" },
} as const;
const post = {
  ...channel, args: { ...channel.args, messageId: "id" }, ids: { ...channel.ids, "chatMessage-id": "messageId" },
  consumes: { ...channel.consumes, messageId: { kind: "teams.post", from: ["teams.posts"], parents: ["teamId", "channelId"] } },
  example: { ...channel.example, messageId: "1610000000000" },
} as const;
const reply = {
  ...post, args: { ...post.args, replyId: "id" }, ids: { ...post.ids, "chatMessage-id1": "replyId" },
  consumes: { ...post.consumes, replyId: {
    kind: "teams.reply", from: ["teams.replies"], parents: ["teamId", "channelId", "messageId"],
  } },
  example: { ...post.example, replyId: "1610000000001" },
} as const;
const chatPath = "/chats/{chat-id}/messages/{chatMessage-id}";
const channelPath = "/teams/{team-id}/channels/{channel-id}";
const postPath = channelPath + "/messages/{chatMessage-id}";
const replyPath = postPath + "/replies/{chatMessage-id1}";
const sharedPath = channelPath + "/sharedWithTeams/{sharedWithChannelTeamInfo-id}";
const textOrNull = { nullable: "string" } as const;
const memberFields = { displayName: textOrNull, roles: [textOrNull] } as const;
const channelFields = { id: "teamsChannelId", displayName: "string", membershipType: textOrNull } as const;
const messageFields = {
  messageType: "string", createdDateTime: textOrNull, lastModifiedDateTime: textOrNull,
  deletedDateTime: textOrNull,
} as const;
const sharedFields = { id: "guid", displayName: "string", isHostTeam: "boolean" } as const;
// A hosted content ID can encode a download location. Seal it before returning the page.
const hostedContent = {
  documentation: "chatmessage-list-hostedcontents", skipSelect: true, skipTop: true,
  fields: { id: "id" },
} as const;
const messageContent = {
  topic: "teams.messageContent", documentation: "chatmessage-get", skipSelect: true, paging: "single", teamsText: true,
  fields: {
    id: "id", text: "string", createdDateTime: textOrNull, lastModifiedDateTime: textOrNull,
    mentions: [{ mentionText: "string" }], attachments: [{ name: textOrNull, contentType: textOrNull }],
  },
} as const;
const channelIdentity = { "channelIdentity.teamId": "teamId", "channelIdentity.channelId": "channelId" } as const;

// Several Teams collection pages disallow $select or $top despite the generated
// parameters. Omit those parameters and retain the local field and size checks.
export const reads: readonly ReadContract[] = [
  defineRead({
    ...get, op: "teams.joined", topic: "teams.membership", target: "me",
    label: { en: "List my teams", es: "Listar mis equipos", ja: "参加中のチームを一覧表示" },
    description: "Show names and archive status for teams you joined directly.",
    terms: "joined teams equipos propios 参加チーム", example: {}, scope: "Team.ReadBasic.All",
    path: "/me/joinedTeams", operationId: "me.ListJoinedTeams", documentation: "user-list-joinedteams",
    skipSelect: true, skipTop: true, fields: { id: "guid", displayName: textOrNull, isArchived: { nullable: "boolean" } },
    produces: { field: "id", kind: "teams.team" },
  }),
  defineRead({
    ...get, op: "teams.presence", topic: "teams.presence", target: "me",
    label: { en: "Check my presence", es: "Consultar mi presencia", ja: "自分のプレゼンスを確認" },
    description: "Show your current availability and activity.",
    terms: "availability status disponibilidad estado 在席状況", example: {}, scope: "Presence.Read",
    path: "/me/presence", operationId: "me.GetPresence", documentation: "presence-get",
    paging: "single", skipSelect: true, fields: { availability: textOrNull, activity: textOrNull },
  }),
  defineRead({
    ...get, ...joined, op: "teams.members", topic: "teams.membership",
    label: { en: "List team members", es: "Listar miembros del equipo", ja: "チームのメンバーを一覧表示" },
    description: "Show names and roles in a team you joined.",
    terms: "team roster roles miembros del equipo チーム メンバー 役割", scope: "TeamMember.Read.All",
    path: "/teams/{team-id}/members", operationId: "teams.ListMembers", documentation: "team-list-members",
    fields: memberFields,
  }),
  defineRead({
    ...get, ...joined, op: "teams.channels", topic: "teams.channels",
    label: { en: "List hosted channels", es: "Listar canales del equipo", ja: "チーム内のチャネルを一覧表示" },
    description: "Show names and membership types of visible channels hosted by a team you joined.",
    terms: "visible private shared channels canales privados compartidos プライベート 共有 チャネル",
    scope: "Channel.ReadBasic.All", path: "/teams/{team-id}/channels",
    operationId: "teams.ListChannels", documentation: "channel-list", skipTop: true,
    fields: channelFields, produces: { field: "id", kind: "teams.channel" },
  }),
  defineRead({
    ...get, ...joined, op: "teams.primaryChannel", topic: "teams.channels",
    label: { en: "Find the primary channel", es: "Buscar el canal principal", ja: "メイン チャネルを確認" },
    description: "Show the name and membership type of a joined team's primary channel.",
    terms: "primary general channel canal principal メイン チャネル", scope: "Channel.ReadBasic.All",
    path: "/teams/{team-id}/primaryChannel", operationId: "teams.GetPrimaryChannel",
    documentation: "team-get-primarychannel", paging: "single",
    fields: channelFields, produces: { field: "id", kind: "teams.channel" },
  }),
  defineRead({
    ...get, ...joined, op: "teams.incomingChannels", topic: "teams.channels",
    label: { en: "List incoming shared channels", es: "Listar canales compartidos entrantes", ja: "他のチームから共有されたチャネルを一覧表示" },
    description: "Show names and types of channels shared with a team you joined.",
    terms: "incoming shared channels canales compartidos entrantes 外部からの共有チャネル",
    scope: "Channel.ReadBasic.All", path: "/teams/{team-id}/incomingChannels",
    operationId: "teams.ListIncomingChannels", documentation: "team-list-incomingchannels", skipTop: true,
    fields: { displayName: "string", membershipType: textOrNull },
  }),
  defineRead({
    ...get, ...channel, op: "teams.channelMembers", topic: "teams.membership",
    label: { en: "List direct channel members", es: "Listar miembros directos del canal", ja: "チャネルの直接メンバーを一覧表示" },
    description: "Show names and roles of direct members in the selected channel.",
    terms: "direct channel members miembros directos del canal チャネル 直接メンバー",
    scope: "ChannelMember.Read.All", path: "/teams/{team-id}/channels/{channel-id}/members",
    operationId: "teams.channels.ListMembers", documentation: "channel-list-members",
    fields: { id: "id", ...memberFields }, produces: { field: "id", kind: "teams.channelMember" },
  }),
  defineRead({
    ...get, ...channel, op: "teams.allChannelMembers", topic: "teams.membership",
    label: { en: "List direct and indirect channel members", es: "Listar miembros directos e indirectos del canal", ja: "チャネルの直接・間接メンバーを一覧表示" },
    description: "Show names and roles including members with access through shared teams.",
    terms: "indirect shared membership miembros indirectos canal compartido 共有チャネル 間接メンバー",
    scope: "ChannelMember.Read.All", path: "/teams/{team-id}/channels/{channel-id}/allMembers",
    operationId: "teams.channels.ListAllMembers", documentation: "channel-list-allmembers", skipTop: true,
    fields: memberFields,
  }),
  defineRead({
    ...get, op: "teams.chats", topic: "teams.chats", target: "chats",
    label: { en: "List my chats", es: "Listar mis chats", ja: "自分のチャットを一覧表示" },
    description: "Show your chat types, creation times and chat update times.",
    terms: "group meeting chat chats de grupo reuniones グループ 会議 チャット", example: { limit: 5 },
    scope: "Chat.ReadBasic", path: "/chats", operationId: "chats.chat.ListChat", documentation: "chat-list",
    skipSelect: true, pagingKey: "$skiptoken",
    fields: { id: "teamsChatId", chatType: "string", createdDateTime: textOrNull, lastUpdatedDateTime: textOrNull },
    produces: { field: "id", kind: "teams.chat" },
  }),
  defineRead({
    ...get, ...chat, op: "teams.chatMembers", topic: "teams.chats",
    label: { en: "List chat participants", es: "Listar participantes del chat", ja: "チャットの参加者を一覧表示" },
    description: "Show names and roles in one of your chats.",
    terms: "chat participants participantes del chat チャット 参加者", scope: "Chat.ReadBasic",
    path: "/chats/{chat-id}/members", operationId: "chats.ListMembers", documentation: "chat-list-members",
    skipSelect: true, skipTop: true, fields: { id: "id", ...memberFields },
    produces: { field: "id", kind: "teams.chatMember" },
  }),
  defineRead({
    ...get, ...chat, op: "teams.chatMessages", topic: "teams.chats",
    label: { en: "List chat message metadata", es: "Listar metadatos de mensajes del chat", ja: "チャット メッセージのメタデータを一覧表示" },
    description: "Show message types and creation, modification and deletion times in one of your chats.",
    terms: "chat messages timestamps mensajes de chat fechas チャット メッセージ 日時", scope: "Chat.Read",
    path: "/chats/{chat-id}/messages", operationId: "chats.ListMessages", documentation: "chat-list-messages",
    skipSelect: true, pagingKey: "$skiptoken", matchArgs: { chatId: "chatId" },
    fields: { id: "id", ...messageFields }, produces: { field: "id", kind: "teams.chatMessage" },
  }),
  defineRead({
    ...get, ...channel, op: "teams.posts", topic: "teams.channels",
    label: { en: "List channel post metadata", es: "Listar metadatos de publicaciones del canal", ja: "チャネル投稿のメタデータを一覧表示" },
    description: "Show types and timestamps for top-level posts in the selected channel.",
    terms: "channel posts threads publicaciones del canal hilos チャネル 投稿 スレッド",
    scope: "ChannelMessage.Read.All", path: "/teams/{team-id}/channels/{channel-id}/messages",
    operationId: "teams.channels.ListMessages", documentation: "channel-list-messages",
    skipSelect: true, pagingKey: "$skiptoken", channelToken: true, matchArgs: channelIdentity,
    fields: { id: "id", ...messageFields }, produces: { field: "id", kind: "teams.post" },
  }),
  defineRead({
    ...get, ...post, op: "teams.replies", topic: "teams.channels",
    label: { en: "List channel reply metadata", es: "Listar metadatos de respuestas del canal", ja: "チャネル返信のメタデータを一覧表示" },
    description: "Show types and timestamps for replies to one selected channel post.",
    terms: "thread replies respuestas del hilo スレッド 返信", scope: "ChannelMessage.Read.All",
    path: "/teams/{team-id}/channels/{channel-id}/messages/{chatMessage-id}/replies",
    operationId: "teams.channels.messages.ListReplies", documentation: "chatmessage-list-replies",
    skipSelect: true, matchArgs: { ...channelIdentity, replyToId: "messageId" },
    fields: { id: "id", ...messageFields }, produces: { field: "id", kind: "teams.reply" },
  }),
  defineRead({
    ...get, ...joined, op: "teams.team", topic: "teams.membership",
    label: { en: "Check a joined team", es: "Consultar un equipo propio", ja: "参加中のチームを確認" },
    description: "Show the selected team's current name and archive status.",
    terms: "team details archived equipo archivado チーム アーカイブ",
    scope: "Team.ReadBasic.All", path: "/teams/{team-id}", operationId: "teams.team.GetTeam", documentation: "team-get",
    paging: "single", fields: { id: "guid", displayName: "string", isArchived: "boolean" },
  }),
  defineRead({
    ...get, ...joined, op: "teams.allChannels", topic: "teams.channels",
    label: { en: "List hosted and incoming channels", es: "Listar canales propios y recibidos", ja: "自チームのチャネルと共有されたチャネルを一覧表示" },
    description: "Show visible hosted and incoming channel names and membership types for one joined team.",
    terms: "all channels shared private todos los canales compartidos privados すべて 共有 プライベート",
    scope: "Channel.ReadBasic.All", path: "/teams/{team-id}/allChannels",
    operationId: "teams.ListAllChannels", documentation: "team-list-allchannels", skipTop: true,
    fields: { displayName: "string", membershipType: textOrNull },
  }),
  defineRead({
    ...get, ...channel, op: "teams.channel", topic: "teams.channels",
    label: { en: "Check a hosted channel", es: "Consultar un canal del equipo", ja: "チーム内のチャネルを確認" },
    description: "Show the selected channel's name, membership type and archive status.",
    terms: "channel details private shared canal privado compartido チャネル 情報 共有 プライベート",
    scope: "Channel.ReadBasic.All", path: channelPath, operationId: "teams.GetChannels", documentation: "channel-get",
    paging: "single", fields: { ...channelFields, isArchived: "boolean" },
  }),
  defineRead({
    ...get, ...channel, op: "teams.channelMember", topic: "teams.membership",
    label: { en: "Check a direct channel member", es: "Consultar un miembro directo del canal", ja: "チャネルの直接メンバーを確認" },
    description: "Show one direct member's current name and roles in the selected channel.",
    terms: "channel member roles miembro directo rol チャネル メンバー 役割",
    scope: "ChannelMember.Read.All", path: channelPath + "/members/{conversationMember-id}",
    operationId: "teams.channels.GetMembers", documentation: "channel-get-members", paging: "single", skipSelect: true,
    args: { ...channel.args, memberId: "id" }, ids: { ...channel.ids, "conversationMember-id": "memberId" },
    consumes: { ...channel.consumes, memberId: {
      kind: "teams.channelMember", from: ["teams.channelMembers"], parents: ["teamId", "channelId"],
    } },
    example: { ...channel.example, memberId: "example" }, fields: { id: "id", ...memberFields },
  }),
  defineRead({
    ...get, ...channel, op: "teams.sharedWith", topic: "teams.membership",
    label: { en: "List teams sharing a channel", es: "Listar equipos que comparten el canal", ja: "チャネルを共有するチームを一覧表示" },
    description: "Show names of teams sharing the selected channel and identify its host.",
    terms: "shared channel host receiving teams canal compartido anfitrión equipos 共有チャネル ホスト チーム",
    scope: "ChannelMember.Read.All", path: channelPath + "/sharedWithTeams", operationId: "teams.channels.ListSharedWithTeams",
    documentation: "sharedwithchannelteaminfo-list", skipTop: true, fields: sharedFields,
    produces: { field: "id", kind: "teams.sharedTeam" },
  }),
  defineRead({
    ...get, ...sharedWith, op: "teams.sharedTeam", topic: "teams.membership",
    label: { en: "Check a team sharing a channel", es: "Consultar un equipo que comparte el canal", ja: "チャネルの共有先チームを確認" },
    description: "Show one team's name and host status for this shared channel.",
    terms: "channel host shared team equipo anfitrión canal compartido 共有チャネル チーム ホスト",
    scope: "ChannelMember.Read.All", path: sharedPath, operationId: "teams.channels.GetSharedWithTeams",
    documentation: "sharedwithchannelteaminfo-get", paging: "single", skipSelect: true, fields: sharedFields,
  }),
  defineRead({
    ...get, ...sharedWith, op: "teams.allowedMembers", topic: "teams.membership",
    label: { en: "List members allowed through a channel share", es: "Listar miembros con acceso por el canal compartido", ja: "共有先チーム経由でアクセスできるメンバーを一覧表示" },
    description: "Show names and roles of people who can access this channel through the selected team.",
    terms: "shared channel indirect access allowed members miembros acceso indirecto 共有チャネル 間接アクセス",
    scope: "ChannelMember.Read.All", path: sharedPath + "/allowedMembers",
    operationId: "teams.channels.sharedWithTeams.ListAllowedMembers", documentation: "sharedwithchannelteaminfo-list-allowedmembers",
    skipTop: true, fields: memberFields,
  }),
  defineRead({
    ...get, ...chat, op: "teams.chat", topic: "teams.chats",
    label: { en: "Check a chat and its visibility", es: "Consultar un chat y su visibilidad", ja: "チャットの情報と表示状態を確認" },
    description: "Show one chat's topic, type and whether it is hidden from your chat list.",
    terms: "chat details visibility hidden topic tema chat oculto チャット 非表示 件名",
    scope: "Chat.ReadBasic", path: "/chats/{chat-id}", operationId: "chats.chat.GetChat", documentation: "chat-get",
    paging: "single", skipSelect: true,
    consumes: { chatId: { kind: "teams.chat", from: ["teams.chats", "teams.chatViews"] } },
    fields: { id: "teamsChatId", topic: textOrNull, chatType: "string", viewpoint: { isHidden: "boolean" } },
  }),
  defineRead({
    ...get, ...chatMessage, ...hostedContent, op: "teams.chatHosted", topic: "teams.chats",
    label: { en: "List inline items in a chat message", es: "Listar elementos insertados en un mensaje de chat", ja: "チャットのメッセージ内の埋め込み項目を一覧表示" },
    description: "List protected references for inline items in one chat message. File bytes and links are omitted.",
    terms: "chat inline media hosted content elementos insertados chat 埋め込み チャット",
    scope: "Chat.Read", path: chatPath + "/hostedContents", operationId: "chats.messages.ListHostedContents",
    produces: { field: "id", kind: "teams.chatHosted" },
  }),
  defineRead({
    ...get, ...post, ...hostedContent, op: "teams.postHosted", topic: "teams.channels",
    label: { en: "List inline items in a channel post", es: "Listar elementos insertados en una publicación", ja: "チャネル投稿内の埋め込み項目を一覧表示" },
    description: "List protected references for inline items in one channel post. File bytes and links are omitted.",
    terms: "channel post inline media hosted content publicación elementos insertados チャネル投稿 埋め込み",
    scope: "ChannelMessage.Read.All", path: postPath + "/hostedContents", operationId: "teams.channels.messages.ListHostedContents",
    produces: { field: "id", kind: "teams.postHosted" },
  }),
  defineRead({
    ...get, ...reply, ...hostedContent, op: "teams.replyHosted", topic: "teams.channels",
    label: { en: "List inline items in a channel reply", es: "Listar elementos insertados en una respuesta del canal", ja: "チャネル返信内の埋め込み項目を一覧表示" },
    description: "List protected references for inline items in one channel reply. File bytes and links are omitted.",
    terms: "channel thread reply inline media hosted content respuesta elementos insertados チャネル返信 埋め込み",
    scope: "ChannelMessage.Read.All", path: replyPath + "/hostedContents",
    operationId: "teams.channels.messages.replies.ListHostedContents", produces: { field: "id", kind: "teams.replyHosted" },
  }),
  defineRead({
    ...get, ...chat, op: "teams.chatMember", topic: "teams.chats",
    label: { en: "Check a chat participant in my organization", es: "Consultar un participante del chat de mi organización", ja: "組織内のチャット参加者を確認" },
    description: "Show a participant's name and roles and provide a protected reference for checking availability.",
    terms: "verify chat participant member roles participante del chat rol チャット参加者 メンバー 役割",
    scope: "Chat.ReadBasic", path: "/chats/{chat-id}/members/{conversationMember-id}",
    operationId: "chats.GetMembers", documentation: "chat-get-members", paging: "single", skipSelect: true, teamsUser: true,
    args: { ...chat.args, memberId: "id" }, ids: { ...chat.ids, "conversationMember-id": "memberId" },
    consumes: { ...chat.consumes, memberId: { kind: "teams.chatMember", from: ["teams.chatMembers"], parents: ["chatId"] } },
    example: { ...chat.example, memberId: "example" }, fields: { id: "id", ...memberFields, userId: "guid" },
    produces: { field: "userId", kind: "teams.participant" },
  }),
  defineRead({
    ...get, op: "teams.memberPresence", topic: "teams.participantPresence", target: "users",
    label: { en: "Check a chat participant's availability", es: "Consultar la disponibilidad de un participante del chat", ja: "チャット参加者のプレゼンスを確認" },
    description: "Check a verified chat participant's availability and activity. Microsoft requires access to presence across your organization.",
    terms: "presence online busy available chat participant presencia disponibilidad participante チャット参加者 在席状況",
    scope: "Presence.Read.All", path: "/users/{user-id}/presence", operationId: "users.GetPresence", documentation: "presence-get",
    paging: "single", skipSelect: true, matchArgs: { id: "userId" },
    args: { userId: "guid" }, ids: { "user-id": "userId" },
    // The presence route takes a directory user alone. Its issuer verifies the
    // tenant and the membership reference retains the chat and roster rights.
    consumes: { userId: { kind: "teams.participant", from: ["teams.chatMember"], global: true } },
    example: { userId: "00000000-0000-4000-8000-000000000003" },
    fields: { availability: textOrNull, activity: textOrNull },
  }),
  defineRead({
    ...get, ...chatMessage, ...messageContent, op: "teams.chatMessage",
    label: { en: "Read a chat message", es: "Leer un mensaje del chat", ja: "チャットのメッセージを読む" },
    description: "Read one chat message's text, mentions, timestamps and attachment names and types. Links and files are omitted.",
    terms: "chat message text mentions attachments mensaje chat menciones adjuntos チャット メッセージ 本文 メンション 添付",
    scope: "Chat.Read", path: chatPath, operationId: "chats.GetMessages", matchArgs: { chatId: "chatId" },
    consumes: { ...chatMessage.consumes, messageId: {
      ...chatMessage.consumes.messageId, from: ["teams.chatMessages", "teams.pinnedMessages"],
    } },
  }),
  defineRead({
    ...get, ...post, ...messageContent, op: "teams.post",
    label: { en: "Read a channel post", es: "Leer una publicación del canal", ja: "チャネルの投稿を読む" },
    description: "Read one channel post's text, mentions, timestamps and attachment names and types. Links and files are omitted.",
    terms: "channel post text mentions attachments publicación menciones adjuntos チャネル 投稿 本文 メンション 添付",
    scope: "ChannelMessage.Read.All", path: postPath, operationId: "teams.channels.GetMessages", matchArgs: channelIdentity,
  }),
  defineRead({
    ...get, ...reply, ...messageContent, op: "teams.reply",
    label: { en: "Read a channel reply", es: "Leer una respuesta del canal", ja: "チャネルの返信を読む" },
    description: "Read one channel reply's text, mentions, timestamps and attachment names and types. Links and files are omitted.",
    terms: "channel reply thread text mentions attachments respuesta hilo menciones adjuntos チャネル 返信 スレッド 本文 メンション 添付",
    scope: "ChannelMessage.Read.All", path: replyPath, operationId: "teams.channels.messages.GetReplies",
    matchArgs: { ...channelIdentity, replyToId: "messageId" },
  }),
  defineRead({
    ...get, op: "teams.chatViews", topic: "teams.chats", target: "me",
    label: { en: "List my chat visibility settings", es: "Listar la visibilidad de mis chats", ja: "自分のチャットの表示状態を一覧表示" },
    description: "Show each chat's type, last update and whether it is hidden from your chat list.",
    terms: "hidden chats visible chat list ocultos visibles lista chats 非表示 チャット 一覧",
    scope: "Chat.ReadBasic", path: "/me/chats", operationId: "me.ListChats", documentation: "chat-list",
    example: { limit: 5 }, skipSelect: true, pagingKey: "$skiptoken",
    fields: { id: "teamsChatId", chatType: "string", lastUpdatedDateTime: textOrNull, viewpoint: { isHidden: "boolean" } },
    produces: { field: "id", kind: "teams.chat" },
  }),
  defineRead({
    ...get, ...chat, op: "teams.pinnedMessages", topic: "teams.chats",
    label: { en: "List pinned chat messages", es: "Listar mensajes anclados en el chat", ja: "チャットのピン留めメッセージを一覧表示" },
    description: "Show protected references to pinned messages in the selected chat. Reading the text requires separate permission.",
    terms: "pinned messages chat mensajes fijados anclados chat ピン留め チャット",
    scope: "Chat.Read", path: "/chats/{chat-id}/pinnedMessages", operationId: "chats.ListPinnedMessages",
    documentation: "chat-list-pinnedmessages", skipSelect: true, skipTop: true, fields: { id: "id" },
    produces: { field: "id", kind: "teams.chatMessage" },
  }),
  defineRead({
    ...get, ...chat, revision: "2", op: "teams.chatTabs", topic: "teams.tabs",
    label: { en: "List tab names in a chat", es: "Listar nombres de pestañas en un chat", ja: "チャットのタブ名を一覧表示" },
    description: "Show tab names in one chat. Microsoft requires permission to read tab names and settings across Teams.",
    terms: "chat tabs names pestañas chat nombres チャット タブ 一覧",
    scope: "TeamsTab.Read.All", path: "/chats/{chat-id}/tabs", operationId: "chats.ListTabs",
    documentation: "chat-list-tabs", skipTop: true, fields: { id: "id", displayName: "string" },
    produces: { field: "id", kind: "teams.chatTab" },
  }),
  defineRead({
    ...get, ...channel, revision: "2", op: "teams.channelTabs", topic: "teams.tabs",
    label: { en: "List tab names in a channel", es: "Listar nombres de pestañas en un canal", ja: "チャネルのタブ名を一覧表示" },
    description: "Show tab names in one channel. Microsoft requires permission to read tab names and settings across Teams.",
    terms: "channel tabs names pestañas canal nombres チャネル タブ 一覧",
    scope: "TeamsTab.Read.All", path: channelPath + "/tabs", operationId: "teams.channels.ListTabs",
    documentation: "channel-list-tabs", skipTop: true, fields: { id: "id", displayName: "string" },
    produces: { field: "id", kind: "teams.channelTab" },
  }),
];

const myChat = {
  ...chat, target: "me",
  consumes: { chatId: { kind: "teams.chat", from: ["teams.chatViews"] } },
} as const;
const tagList = {
  ...get, ...joined, topic: "teams.tags", scope: "TeamworkTag.Read", skipSelect: true,
} as const;
const tag = {
  ...tagList, args: { ...joined.args, tagId: "id" }, ids: { ...joined.ids, "teamworkTag-id": "tagId" },
  consumes: { ...joined.consumes, tagId: { kind: "teams.tag", from: ["teams.tags"], parents: ["teamId"] } },
  example: { ...joined.example, tagId: "selected" },
} as const;
const tagPath = "/teams/{team-id}/tags/{teamworkTag-id}";
const tagFields = { id: "id", displayName: "string", memberCount: "number" } as const;

function hostedItem(parent: typeof chatMessage | typeof post | typeof reply | typeof accountMessage,
  issuer: "teams.chatHosted" | "teams.postHosted" | "teams.replyHosted" | "teams.userHosted") {
  return {
    ...get, ...parent, paging: "single", skipSelect: true, documentation: "chatmessagehostedcontent-get",
    args: { ...parent.args, hostedId: "id" }, ids: { ...parent.ids, "chatMessageHostedContent-id": "hostedId" },
    consumes: { ...parent.consumes, hostedId: { kind: issuer, from: [issuer], parents: Object.keys(parent.args) } },
    example: { ...parent.example, hostedId: "selected" }, fields: { id: "id" },
  } as const;
}

// Catalog evidence only. No additional right is available through an existing grant.
export const pendingTeamsReads: readonly ReadContract[] = [
  defineRead({
    ...get, ...myChat, op: "teams.myChat", topic: "teams.chats",
    label: { en: "Check my chat read position", es: "Consultar hasta cuándo he leído un chat", ja: "チャットの自分の既読位置を確認" },
    description: "Show when you last read the selected chat and whether it is hidden from your list.",
    terms: "chat last read visibility última lectura visibilidad chat チャット 既読 非表示",
    scope: "Chat.ReadBasic", path: "/me/chats/{chat-id}", operationId: "me.GetChats", documentation: "chat-get",
    paging: "single", skipSelect: true,
    fields: { id: "teamsChatId", viewpoint: { isHidden: "boolean", lastMessageReadDateTime: textOrNull } },
  }),
  defineRead({
    ...get, ...myChat, op: "teams.myChatMessages", topic: "teams.chats",
    label: { en: "List messages from my chat list", es: "Listar mensajes de un chat de mi lista", ja: "自分のチャット一覧からメッセージを一覧表示" },
    description: "List message types and timestamps in a chat from your visibility list. Reading text requires separate permission.",
    terms: "my chat message metadata timestamps metadatos de mensajes de mi chat 自分のチャット メッセージ 日時",
    scope: "Chat.Read", path: "/me/chats/{chat-id}/messages", operationId: "me.chats.ListMessages",
    documentation: "chat-list-messages", skipSelect: true, pagingKey: "$skiptoken", matchArgs: { chatId: "chatId" },
    fields: { id: "id", ...messageFields }, produces: { field: "id", kind: "teams.myChatMessage" },
  }),
  defineRead({
    ...get, ...chatMessage, ...messageContent, target: "me", op: "teams.myChatMessage",
    label: { en: "Read one message from my chat list", es: "Leer un mensaje de un chat de mi lista", ja: "自分のチャット一覧からメッセージを読む" },
    description: "Read one selected message's text, timestamps, mention labels and attachment names and types. Omit links and files.",
    terms: "my chat message mentions attachment names mensaje menciones adjuntos 自分のチャット 本文 メンション 添付",
    scope: "Chat.Read", path: "/me" + chatPath, operationId: "me.chats.GetMessages", matchArgs: { chatId: "chatId" },
    consumes: { ...myChat.consumes, messageId: { kind: "teams.myChatMessage", from: ["teams.myChatMessages"], parents: ["chatId"] } },
  }),
  defineRead({
    ...hostedItem(chatMessage, "teams.chatHosted"), op: "teams.chatHostedItem", topic: "teams.chats",
    label: { en: "Check an inline chat item", es: "Comprobar un elemento insertado del chat", ja: "チャットの埋め込み項目を確認" },
    description: "Check whether an inline item is still available in the selected chat message. Return only its protected reference.",
    terms: "chat inline item reference elemento insertado chat チャット 埋め込み 確認",
    scope: "Chat.Read", path: chatPath + "/hostedContents/{chatMessageHostedContent-id}", operationId: "chats.messages.GetHostedContents",
  }),
  defineRead({
    ...hostedItem(post, "teams.postHosted"), op: "teams.postHostedItem", topic: "teams.channels",
    label: { en: "Check an inline channel post item", es: "Comprobar un elemento insertado de una publicación", ja: "チャネル投稿の埋め込み項目を確認" },
    description: "Check whether an inline item is still available in the selected channel post. Return only its protected reference.",
    terms: "channel post inline item elemento insertado publicación canal チャネル 投稿 埋め込み",
    scope: "ChannelMessage.Read.All", path: postPath + "/hostedContents/{chatMessageHostedContent-id}",
    operationId: "teams.channels.messages.GetHostedContents",
  }),
  defineRead({
    ...hostedItem(reply, "teams.replyHosted"), op: "teams.replyHostedItem", topic: "teams.channels",
    label: { en: "Check an inline channel reply item", es: "Comprobar un elemento insertado de una respuesta", ja: "チャネル返信の埋め込み項目を確認" },
    description: "Check whether an inline item is still available in the selected channel reply. Return only its protected reference.",
    terms: "channel thread reply inline item elemento insertado respuesta canal チャネル 返信 埋め込み",
    scope: "ChannelMessage.Read.All", path: replyPath + "/hostedContents/{chatMessageHostedContent-id}",
    operationId: "teams.channels.messages.replies.GetHostedContents",
  }),
  defineRead({
    ...get, ...chat, op: "teams.chatTab", topic: "teams.tabs", paging: "single",
    label: { en: "Check one chat tab name", es: "Consultar el nombre de una pestaña del chat", ja: "チャットのタブ名を確認" },
    description: "Check one chat tab name without opening its app or links. Microsoft requires access to tab settings across Teams.",
    terms: "chat tab name nombre pestaña chat チャット タブ名",
    scope: "TeamsTab.Read.All", path: "/chats/{chat-id}/tabs/{teamsTab-id}", operationId: "chats.GetTabs", documentation: "chat-get-tabs",
    args: { ...chat.args, tabId: "id" }, ids: { ...chat.ids, "teamsTab-id": "tabId" },
    consumes: { ...chat.consumes, tabId: { kind: "teams.chatTab", from: ["teams.chatTabs"], parents: ["chatId"] } },
    example: { ...chat.example, tabId: "selected" }, fields: { id: "id", displayName: "string" },
  }),
  defineRead({
    ...get, ...channel, op: "teams.channelTab", topic: "teams.tabs", paging: "single",
    label: { en: "Check one channel tab name", es: "Consultar el nombre de una pestaña del canal", ja: "チャネルのタブ名を確認" },
    description: "Check one channel tab name without opening its app or links. Microsoft requires access to tab settings across Teams.",
    terms: "channel tab name nombre pestaña canal チャネル タブ名",
    scope: "TeamsTab.Read.All", path: channelPath + "/tabs/{teamsTab-id}", operationId: "teams.channels.GetTabs",
    documentation: "channel-get-tabs", args: { ...channel.args, tabId: "id" }, ids: { ...channel.ids, "teamsTab-id": "tabId" },
    consumes: { ...channel.consumes, tabId: { kind: "teams.channelTab", from: ["teams.channelTabs"], parents: ["teamId", "channelId"] } },
    example: { ...channel.example, tabId: "selected" }, fields: { id: "id", displayName: "string" },
  }),
  defineRead({
    ...tagList, op: "teams.tags", label: { en: "List team mention tags", es: "Listar etiquetas de mención del equipo", ja: "チームのメンション用タグを一覧表示" },
    description: "List tag names and member counts in a team you joined. Microsoft requires permission to read Teams tags and membership.",
    terms: "mention tags team members etiquetas mención equipo チーム メンション タグ",
    path: "/teams/{team-id}/tags", operationId: "teams.ListTags", documentation: "teamworktag-list",
    fields: tagFields, matchArgs: { teamId: "teamId" }, produces: { field: "id", kind: "teams.tag" },
  }),
  defineRead({
    ...tag, op: "teams.tag", paging: "single",
    label: { en: "Check one team mention tag", es: "Consultar una etiqueta de mención del equipo", ja: "チームのメンション用タグを確認" },
    description: "Check a selected team tag's name and member count. Microsoft requires permission to read Teams tags and membership.",
    terms: "mention tag name count etiqueta mención miembros メンション タグ 人数",
    path: tagPath, operationId: "teams.GetTags", documentation: "teamworktag-get", fields: tagFields, matchArgs: { teamId: "teamId" },
  }),
  defineRead({
    ...tag, op: "teams.tagMembers",
    label: { en: "List team tag members", es: "Listar miembros de una etiqueta del equipo", ja: "チームのタグのメンバーを一覧表示" },
    description: "List names assigned to one team tag. Microsoft requires permission to read Teams tags and membership.",
    terms: "team tag members mention miembros etiqueta equipo チーム タグ メンバー",
    path: tagPath + "/members", operationId: "teams.tags.ListMembers", documentation: "teamworktagmember-list",
    fields: { id: "id", displayName: textOrNull }, produces: { field: "id", kind: "teams.tagMember" },
  }),
  defineRead({
    ...tag, op: "teams.tagMember", paging: "single",
    label: { en: "Check a team tag member", es: "Consultar un miembro de una etiqueta del equipo", ja: "チームのタグのメンバーを確認" },
    description: "Check one person's name in a team tag. Microsoft requires permission to read Teams tags and membership.",
    terms: "team tag member name miembro etiqueta equipo nombre チーム タグ メンバー 名前",
    path: tagPath + "/members/{teamworkTagMember-id}", operationId: "teams.tags.GetMembers", documentation: "teamworktagmember-get",
    args: { ...tag.args, memberId: "id" }, ids: { ...tag.ids, "teamworkTagMember-id": "memberId" },
    consumes: { ...tag.consumes, memberId: { kind: "teams.tagMember", from: ["teams.tagMembers"], parents: ["teamId", "tagId"] } },
    example: { ...tag.example, memberId: "selected" }, fields: { id: "id", displayName: textOrNull },
  }),
];

// Evidence only. A shared-channel host does not confer a joined-team handle,
// and a chat visibility reference cannot issue a contact or mention target.
export const heldTeamsReads: readonly ReadContract[] = [
  defineRead({
    ...get, op: "teams.associatedTeams", topic: "teams.membership", target: "me",
    label: { en: "List my associated teams", es: "Listar mis equipos asociados", ja: "自分に関連するチームを一覧表示" },
    description: "List team names, including teams that host channels shared with you. This does not establish direct membership.",
    terms: "associated teams shared channels hosts equipos asociados canales compartidos 関連チーム 共有チャネル",
    scope: "Team.ReadBasic.All", path: "/me/teamwork/associatedTeams", operationId: "me.teamwork.ListAssociatedTeams",
    documentation: "associatedteaminfo-list", skipSelect: true, skipTop: true, example: {}, fields: { displayName: "string" },
  }),
  defineRead({
    ...get, ...myChat, op: "teams.myChatMembers", topic: "teams.chats",
    label: { en: "List participants from my chat list", es: "Listar participantes de un chat de mi lista", ja: "自分のチャット一覧から参加者を一覧表示" },
    description: "Show names and roles in one chat selected from your visibility list. Participants can include guests.",
    terms: "chat participants roles members guests participantes roles invitados チャット 参加者 役割 ゲスト",
    scope: "Chat.ReadBasic", path: "/me/chats/{chat-id}/members", operationId: "me.chats.ListMembers",
    documentation: "chat-list-members", skipSelect: true, skipTop: true, fields: memberFields,
  }),
  defineRead({
    ...get, ...channel, op: "teams.myChannelAccess", topic: "teams.membership", teamsSelf: true,
    label: { en: "Check my channel access", es: "Comprobar mi acceso al canal", ja: "自分のチャネルへのアクセスを確認" },
    description: "Check whether you can access one channel in a joined team. Microsoft requires permission to read channel membership.",
    terms: "my channel access shared private acceso canal privado compartido チャネル アクセス 権限",
    scope: "ChannelMember.Read.All", operationId: "teams.team.channels.channel.doesUserHaveAccess",
    path: channelPath + "/doesUserHaveAccess(userId='@userId',tenantId='@tenantId',userPrincipalName='@userPrincipalName')",
    documentation: "channel-doesuserhaveaccess", paging: "single", skipSelect: true, fields: { value: "boolean" },
  }),
  defineRead({
    ...get, op: "teams.myLocale", topic: "teams.settings", target: "users", teamsSelf: true,
    label: { en: "Check my Teams locale", es: "Consultar mi configuración regional de Teams", ja: "自分の Teams の地域設定を確認" },
    description: "Show your language and region setting in Teams. Microsoft requires access to your Teams settings.",
    terms: "my Teams locale language region idioma región configuración regional Teams 言語 地域 設定",
    scope: "UserTeamwork.Read", path: "/users/{user-id}/teamwork", operationId: "users.GetTeamwork",
    documentation: "userteamwork-get", paging: "single", skipSelect: true, example: {}, fields: { locale: "string" },
  }),
];

// These transports are held for offline catalog verification. A /users chat
// route derives its user from the signed-in account. Its child references
// stay separate from both the /me and the /chats authorities.
const accountChat = {
  ...get, ...myChat, target: "users", teamsSelf: true, skipSelect: true, scope: "Chat.ReadBasic", topic: "teams.chats",
} as const;
const accountMessage = {
  ...accountChat, scope: "Chat.Read", args: chatMessage.args, ids: chatMessage.ids, example: chatMessage.example,
  consumes: { ...myChat.consumes, messageId: { kind: "teams.userMessage", from: ["teams.userMessages"], parents: ["chatId"] } },
} as const;
const userPath = "/users/{user-id}/chats/{chat-id}";
const userMessagePath = userPath + "/messages/{chatMessage-id}";

const sectionList = {
  ...get, version: "beta", topic: "teams.sections", target: "users", scope: "TeamworkSection.Read",
  teamsSelf: true, skipSelect: true,
} as const;
const sectionPath = "/users/{user-id}/teamwork/sections";
const section = {
  ...sectionList, args: { sectionId: "id" }, ids: { "teamworkSection-id": "sectionId" },
  consumes: { sectionId: { kind: "teams.section", from: ["teams.sections"] } }, example: { sectionId: "selected" },
} as const;
const channelTagList = {
  ...get, ...channel, version: "beta", topic: "teams.tags", scope: "TeamworkTag.Read", skipSelect: true,
} as const;
const channelTagPath = channelPath + "/tags/{teamworkChannelTag-id}";
const channelTag = {
  ...channelTagList, args: { ...channel.args, tagId: "id" }, ids: { ...channel.ids, "teamworkChannelTag-id": "tagId" },
  consumes: { ...channel.consumes, tagId: { kind: "teams.channelTag", from: ["teams.channelTags"], parents: ["teamId", "channelId"] } },
  example: { ...channel.example, tagId: "selected" },
} as const;

export const familyTeamsReads: readonly ReadContract[] = [
  defineRead({
    ...get, ...joined, op: "teams.members.select", topic: "teams.membership",
    label: { en: "Select a team member", es: "Seleccionar un miembro del equipo", ja: "チームのメンバーを選択" },
    description: "List names to select a member in one team you joined. Microsoft requires access to team membership across your organization.",
    terms: "select team member elegir miembro del equipo チーム メンバー 選択", scope: "TeamMember.Read.All",
    path: "/teams/{team-id}/members", operationId: "teams.ListMembers", documentation: "team-list-members",
    fields: { id: "id", displayName: textOrNull }, produces: { field: "id", kind: "teams.member" },
  }),
  defineRead({
    ...get, ...joined, op: "teams.member", topic: "teams.membership",
    label: { en: "Check a team member’s roles", es: "Consultar los roles de un miembro del equipo", ja: "チームメンバーの役割を確認" },
    description: "Check one selected member’s name and roles in a team you joined. Microsoft requires access to team membership across your organization.",
    terms: "team member roles guest owner roles miembro equipo invitado propietario チーム メンバー 役割",
    scope: "TeamMember.Read.All", path: "/teams/{team-id}/members/{conversationMember-id}",
    operationId: "teams.GetMembers", documentation: "team-get-members", paging: "single", skipSelect: true,
    args: { ...joined.args, memberId: "id" }, ids: { ...joined.ids, "conversationMember-id": "memberId" },
    consumes: { ...joined.consumes, memberId: { kind: "teams.member", from: ["teams.members.select"], parents: ["teamId"] } },
    example: { ...joined.example, memberId: "selected" }, fields: { id: "id", ...memberFields },
  }),
  defineRead({
    ...get, op: "teams.participantTeams", topic: "teams.membership", target: "users",
    label: { en: "List a chat participant’s teams", es: "Listar los equipos de un participante del chat", ja: "チャット参加者の所属チームを一覧表示" },
    description: "Show team names and archive status for a verified participant in your organization. This can reveal membership in teams you have not joined.",
    terms: "participant joined teams membership participante equipos pertenencia チャット 参加者 所属チーム",
    scope: "Team.ReadBasic.All", path: "/users/{user-id}/joinedTeams", operationId: "users.ListJoinedTeams",
    documentation: "user-list-joinedteams", skipSelect: true, skipTop: true,
    args: { userId: "guid" }, ids: { "user-id": "userId" },
    consumes: { userId: { kind: "teams.participant", from: ["teams.chatMember"], global: true } },
    example: { userId: "00000000-0000-4000-8000-000000000003" },
    fields: { displayName: "string", isArchived: { nullable: "boolean" } },
  }),
  defineRead({
    ...accountChat, op: "teams.userChat", paging: "single",
    label: { en: "Check my chat type and dates (signed-in user ID)", es: "Consultar el tipo y las fechas de mi chat (id. del usuario actual)", ja: "自分のチャットの種類と日時を確認（サインイン中のユーザー ID）" },
    description: "Show the selected chat’s type, creation date and last update for your signed-in account.",
    terms: "chat type created updated tipo fechas chat チャット 種類 作成 更新",
    path: userPath, operationId: "users.GetChats", documentation: "chat-get",
    fields: { id: "teamsChatId", chatType: "string", createdDateTime: textOrNull, lastUpdatedDateTime: textOrNull },
  }),
  defineRead({
    ...accountChat, op: "teams.userChatMembers", skipTop: true,
    label: { en: "Select a participant in my chat (signed-in user ID)", es: "Seleccionar un participante de mi chat (id. del usuario actual)", ja: "自分のチャットの参加者を選択（サインイン中のユーザー ID）" },
    description: "List names to select a participant in a chat for your signed-in account. Participants can include guests.",
    terms: "chat select participant names elegir participante chat チャット 参加者 選択",
    path: userPath + "/members", operationId: "users.chats.ListMembers", documentation: "chat-list-members",
    fields: { id: "id", displayName: textOrNull }, produces: { field: "id", kind: "teams.userChatMember" },
  }),
  defineRead({
    ...accountChat, op: "teams.userChatMember", paging: "single",
    label: { en: "Check a participant’s roles in my chat (signed-in user ID)", es: "Consultar los roles de un participante de mi chat (id. del usuario actual)", ja: "自分のチャットの参加者の役割を確認（サインイン中のユーザー ID）" },
    description: "Check the selected participant’s name and roles in one chat for your signed-in account.",
    terms: "chat participant roles roles participante chat チャット 参加者 役割",
    path: userPath + "/members/{conversationMember-id}", operationId: "users.chats.GetMembers", documentation: "chat-get-members",
    args: { ...myChat.args, memberId: "id" }, ids: { ...myChat.ids, "conversationMember-id": "memberId" },
    consumes: { ...myChat.consumes, memberId: { kind: "teams.userChatMember", from: ["teams.userChatMembers"], parents: ["chatId"] } },
    example: { ...myChat.example, memberId: "selected" }, fields: { id: "id", ...memberFields },
  }),
  defineRead({
    ...accountChat, op: "teams.userMessages", scope: "Chat.Read",
    label: { en: "Select a message in my chat (signed-in user ID)", es: "Seleccionar un mensaje de mi chat (id. del usuario actual)", ja: "自分のチャットのメッセージを選択（サインイン中のユーザー ID）" },
    description: "List message types and dates in one chat for your signed-in account. Microsoft requires access to chat messages.",
    terms: "chat messages dates type mensajes fechas tipo チャット メッセージ 日時",
    path: userPath + "/messages", operationId: "users.chats.ListMessages", documentation: "chat-list-messages",
    pagingKey: "$skiptoken", matchArgs: { chatId: "chatId" }, fields: { id: "id", ...messageFields },
    produces: { field: "id", kind: "teams.userMessage" },
  }),
  defineRead({
    ...accountMessage, ...messageContent, op: "teams.userMessage",
    label: { en: "Read a selected message in my chat (signed-in user ID)", es: "Leer un mensaje seleccionado de mi chat (id. del usuario actual)", ja: "自分のチャットで選択したメッセージを読む（サインイン中のユーザー ID）" },
    description: "Read one message’s text, dates, mention labels and attachment names and types for your signed-in account. Omit links and files.",
    terms: "chat message mentions attachment names mensaje chat menciones adjuntos チャット 本文 メンション 添付",
    path: userMessagePath, operationId: "users.chats.GetMessages", matchArgs: { chatId: "chatId" },
  }),
  defineRead({
    ...accountMessage, ...hostedContent, op: "teams.userHosted",
    label: { en: "List inline items in my chat message (signed-in user ID)", es: "Listar elementos insertados en un mensaje de mi chat (id. del usuario actual)", ja: "自分のチャットメッセージの埋め込み項目を一覧表示（サインイン中のユーザー ID）" },
    description: "List protected references to inline items in a selected message without downloading media. Microsoft requires access to chat messages.",
    terms: "chat inline references elementos insertados chat チャット 埋め込み 項目",
    path: userMessagePath + "/hostedContents", operationId: "users.chats.messages.ListHostedContents",
    produces: { field: "id", kind: "teams.userHosted" },
  }),
  defineRead({
    ...hostedItem(accountMessage, "teams.userHosted"), op: "teams.userHostedItem", topic: "teams.chats",
    label: { en: "Check an inline item in my chat (signed-in user ID)", es: "Comprobar un elemento insertado de mi chat (id. del usuario actual)", ja: "自分のチャットの埋め込み項目を確認（サインイン中のユーザー ID）" },
    description: "Check that one inline item still exists in the selected message. Return its protected reference without downloading media.",
    terms: "chat inline item check comprobar elemento insertado chat チャット 埋め込み 確認",
    scope: "Chat.Read", path: userMessagePath + "/hostedContents/{chatMessageHostedContent-id}",
    operationId: "users.chats.messages.GetHostedContents",
  }),
  defineRead({
    ...get, op: "teams.participantStatus", topic: "teams.presence", target: "communications",
    label: { en: "Check a chat participant’s presence through Communications", es: "Consultar la presencia de un participante del chat mediante Comunicaciones", ja: "コミュニケーションでチャット参加者のプレゼンスを確認" },
    description: "Check the availability and activity of a verified chat participant through Communications. Microsoft requires access to presence across your organization.",
    terms: "communications participant presence availability comunicaciones presencia participante プレゼンス 参加者 在席",
    scope: "Presence.Read.All", path: "/communications/presences/{presence-id}", operationId: "communications.GetPresences",
    documentation: "presence-get", paging: "single", skipSelect: true, matchArgs: { id: "userId" },
    args: { userId: "guid" }, ids: { "presence-id": "userId" },
    consumes: { userId: { kind: "teams.participant", from: ["teams.chatMember"], global: true } },
    example: { userId: "00000000-0000-4000-8000-000000000003" }, fields: { id: "guid", availability: textOrNull, activity: textOrNull },
  }),
  defineRead({
    ...channelTagList, op: "teams.channelTags",
    label: { en: "List channel mention tags", es: "Listar etiquetas de mención del canal", ja: "チャネルのメンション用タグを一覧表示" },
    description: "List tag names and member counts in a channel hosted by a team you joined. Microsoft requires access to Teams tags and membership.",
    terms: "channel mention tags count etiquetas menciones canal チャネル メンション タグ 人数",
    path: channelPath + "/tags", operationId: "teams.channels.ListTags", documentation: "channel-list-tags",
    pagingKey: "$skiptoken", matchArgs: { teamId: "teamId", channelId: "channelId" }, fields: tagFields,
    produces: { field: "id", kind: "teams.channelTag" },
  }),
  defineRead({
    ...channelTag, op: "teams.channelTag", paging: "single",
    label: { en: "Check a channel mention tag", es: "Consultar una etiqueta de mención del canal", ja: "チャネルのメンション用タグを確認" },
    description: "Check a selected channel tag’s name and member count. Microsoft requires access to Teams tags and membership.",
    terms: "channel tag name members etiqueta canal miembros チャネル タグ 名前 人数",
    path: channelTagPath, operationId: "teams.channels.GetTags", documentation: "teamworkchanneltag-get",
    matchArgs: { teamId: "teamId", channelId: "channelId" }, fields: tagFields,
  }),
  defineRead({
    ...channelTag, op: "teams.channelTagMembers", pagingKey: "$skiptoken",
    label: { en: "List channel tag members", es: "Listar miembros de una etiqueta del canal", ja: "チャネルのタグのメンバーを一覧表示" },
    description: "List names assigned to a selected channel tag. Only pages with verified members from your organization are available.",
    terms: "channel tag members miembros etiqueta canal チャネル タグ メンバー",
    path: channelTagPath + "/members", operationId: "teams.channels.tags.ListMembers", documentation: "teamworkchanneltag-list-members",
    fields: { id: "id", displayName: textOrNull }, produces: { field: "id", kind: "teams.channelTagMember" },
  }),
  defineRead({
    ...channelTag, op: "teams.channelTagMember", paging: "single",
    label: { en: "Check a channel tag member", es: "Consultar un miembro de una etiqueta del canal", ja: "チャネルのタグのメンバーを確認" },
    description: "Check the selected person’s name in the same channel tag. Microsoft requires access to Teams tags and membership.",
    terms: "channel tag member name miembro etiqueta canal nombre チャネル タグ メンバー 名前",
    path: channelTagPath + "/members/{teamworkTagMember-id}", operationId: "teams.channels.tags.GetMembers",
    documentation: "teamworkchanneltag-get-members", args: { ...channelTag.args, memberId: "id" },
    ids: { ...channelTag.ids, "teamworkTagMember-id": "memberId" }, example: { ...channelTag.example, memberId: "selected" },
    consumes: { ...channelTag.consumes, memberId: {
      kind: "teams.channelTagMember", from: ["teams.channelTagMembers"], parents: ["teamId", "channelId", "tagId"],
    } }, fields: { id: "id", displayName: textOrNull },
  }),
  defineRead({
    ...sectionList, op: "teams.sections", skipTop: true, example: {},
    label: { en: "List my custom chat sections", es: "Listar mis secciones de chat personalizadas", ja: "自分のカスタムチャットセクションを一覧表示" },
    description: "Show the names of custom sections in your Teams chat list. Exclude system sections and conversation details.",
    terms: "custom chat sections secciones chat personalizadas チャット カスタム セクション",
    path: sectionPath, operationId: "users.teamwork.ListSections", documentation: "userteamwork-list-sections",
    fields: { id: "id", displayName: "string" }, produces: { field: "id", kind: "teams.section" },
  }),
  defineRead({
    ...section, op: "teams.section", paging: "single",
    label: { en: "Check my chat section settings", es: "Consultar la configuración de mi sección de chat", ja: "自分のチャットセクションの設定を確認" },
    description: "Show a custom section’s name, sort order and last update without opening any conversations.",
    terms: "chat section sort updated sección chat orden fecha チャット セクション 並べ替え 更新",
    path: sectionPath + "/{teamworkSection-id}", operationId: "users.teamwork.GetSections", documentation: "teamworksection-get",
    fields: { id: "id", displayName: "string", sortType: "string", lastModifiedDateTime: "string" },
  }),
  defineRead({
    ...section, op: "teams.sectionItems", skipTop: true,
    label: { en: "List item types in my chat section", es: "Listar tipos de elementos de mi sección de chat", ja: "自分のチャットセクションの項目の種類を一覧表示" },
    description: "Show the types of items in a custom section and when they were added or updated. Omit identifiers and messages.",
    terms: "chat section items dates tipos elementos sección chat チャット セクション 項目 日時",
    path: sectionPath + "/{teamworkSection-id}/items", operationId: "users.teamwork.sections.ListItems",
    documentation: "teamworksection-list-items", fields: { itemType: "string", createdDateTime: "string", lastModifiedDateTime: "string" },
  }),
];

// The beta allMembers picker and detail use the same membership namespace.
// Even an entry that also appears on /members carries no direct-member right.
const accessMembers = {
  ...get, ...channel, version: "beta", topic: "teams.membership", scope: "ChannelMember.Read.All", skipSelect: true,
} as const;
export const channelRosterReads: readonly ReadContract[] = [
  defineRead({
    ...accessMembers, op: "teams.accessMembers", skipTop: true,
    label: { en: "Select a direct or indirect channel member", es: "Seleccionar un miembro directo o indirecto del canal", ja: "チャネルの直接または間接メンバーを選択" },
    description: "List names of people with channel access, including people from other organizations and members of teams sharing the channel.",
    terms: "channel access shared indirect members acceso canal compartido miembros indirectos 共有チャネル 間接メンバー",
    path: channelPath + "/allMembers", operationId: "teams.channels.ListAllMembers", documentation: "channel-list-allmembers",
    fields: { id: "id", displayName: textOrNull }, produces: { field: "id", kind: "teams.accessMember" },
  }),
  defineRead({
    ...accessMembers, op: "teams.accessMember", paging: "single",
    label: { en: "Check a direct or indirect channel member’s roles", es: "Consultar los roles de un miembro directo o indirecto del canal", ja: "チャネルの直接または間接メンバーの役割を確認" },
    description: "Check one person’s name and roles in a hosted channel. Membership may come through a shared team in another organization.",
    terms: "channel membership roles shared access roles canal compartido チャネル メンバー 役割 共有",
    path: channelPath + "/allMembers/{conversationMember-id}", operationId: "teams.channels.GetAllMembers",
    documentation: "channel-get-allmembers", args: { ...channel.args, memberId: "id" },
    ids: { ...channel.ids, "conversationMember-id": "memberId" }, example: { ...channel.example, memberId: "selected" },
    consumes: { ...channel.consumes, memberId: { kind: "teams.accessMember", from: ["teams.accessMembers"], parents: ["teamId", "channelId"] } },
    fields: { id: "id", ...memberFields },
  }),
];
