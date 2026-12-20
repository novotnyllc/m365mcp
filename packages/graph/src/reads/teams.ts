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
    ...get, ...chat, op: "teams.chatTabs", topic: "teams.tabs",
    label: { en: "List tab names in a chat", es: "Listar nombres de pestañas en un chat", ja: "チャットのタブ名を一覧表示" },
    description: "Show tab names in one chat. Microsoft requires permission to read tab names and settings across Teams.",
    terms: "chat tabs names pestañas chat nombres チャット タブ 一覧",
    scope: "TeamsTab.Read.All", path: "/chats/{chat-id}/tabs", operationId: "chats.ListTabs",
    documentation: "chat-list-tabs", skipTop: true, fields: { displayName: "string" },
  }),
  defineRead({
    ...get, ...channel, op: "teams.channelTabs", topic: "teams.tabs",
    label: { en: "List tab names in a channel", es: "Listar nombres de pestañas en un canal", ja: "チャネルのタブ名を一覧表示" },
    description: "Show tab names in one channel. Microsoft requires permission to read tab names and settings across Teams.",
    terms: "channel tabs names pestañas canal nombres チャネル タブ 一覧",
    scope: "TeamsTab.Read.All", path: channelPath + "/tabs", operationId: "teams.channels.ListTabs",
    documentation: "channel-list-tabs", skipTop: true, fields: { displayName: "string" },
  }),
];
