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
const textOrNull = { nullable: "string" } as const;
const memberFields = { displayName: textOrNull, roles: [textOrNull] } as const;
const channelFields = { id: "teamsChannelId", displayName: "string", membershipType: textOrNull } as const;
const messageFields = {
  messageType: "string", createdDateTime: textOrNull, lastModifiedDateTime: textOrNull,
  deletedDateTime: textOrNull,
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
    ...get, ...channel, op: "teams.replies", topic: "teams.channels",
    label: { en: "List channel reply metadata", es: "Listar metadatos de respuestas del canal", ja: "チャネル返信のメタデータを一覧表示" },
    description: "Show types and timestamps for replies to one selected channel post.",
    terms: "thread replies respuestas del hilo スレッド 返信", scope: "ChannelMessage.Read.All",
    path: "/teams/{team-id}/channels/{channel-id}/messages/{chatMessage-id}/replies",
    operationId: "teams.channels.messages.ListReplies", documentation: "chatmessage-list-replies",
    args: { ...channel.args, messageId: "id" }, ids: { ...channel.ids, "chatMessage-id": "messageId" },
    example: { ...channel.example, messageId: "1610000000000" },
    consumes: { ...channel.consumes, messageId: { kind: "teams.post", from: ["teams.posts"], parents: ["teamId", "channelId"] } },
    skipSelect: true, matchArgs: { ...channelIdentity, replyToId: "messageId" },
    fields: { id: "id", ...messageFields }, produces: { field: "id", kind: "teams.reply" },
  }),
];
