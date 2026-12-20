import { defineRead, type ReadContract } from "../contracts.ts";

const read = {
  source: "Calendar", topic: "calendar.shared", version: "v1.0", revision: "1",
  target: "users", method: "GET", effect: "read",
} as const;

export const calendarMemberLookup = defineRead({
  ...read, source: "Directory", op: "calendar.shared.lookup", sharedMember: "calendar",
  path: "/users", operationId: "users.user.ListUser", documentation: "user-list", scope: "User.Read.All",
  args: { email: "smtp" }, filter: { field: "mail", op: "eq", arg: "email" }, example: { email: "pat@example.invalid" },
  paging: "page", fields: { id: "guid", displayName: "string", mail: "string" },
  produces: { field: "id", kind: "calendar.sharedPeer" },
  label: { en: "Find a shared calendar owner", es: "Buscar al propietario de un calendario compartido", ja: "共有予定表の所有者を検索" },
  terms: "shared calendar owner exact email calendario compartido propietario correo 共有予定表 所有者 メール",
  description: "Check one organization member by exact email. Microsoft requires access to all user profiles. Calendar access is checked separately.",
});

const path = "/users/{user-id}/calendar";
const primary = {
  ...read, scope: "Calendars.Read.Shared", sharedResource: "calendar",
  ids: { "user-id": "userId" }, args: { userId: "guid" },
  consumes: { userId: { kind: "calendar.sharedPeer", from: ["calendar.shared.lookup"] } },
  example: { userId: "11111111-1111-4111-8111-111111111111" },
} as const;
const events = {
  ...primary, args: { ...primary.args, calendarId: "id" }, example: { ...primary.example, calendarId: "Calendar=" },
  consumes: { ...primary.consumes,
    calendarId: { kind: "calendar.sharedPrimary", from: ["calendar.shared.primary"], parents: ["userId"] } },
} as const;
const time = { dateTime: "string", timeZone: "string" } as const;
const summary = {
  id: "id", subject: { nullable: "string" }, start: time, end: time, type: "string", isAllDay: "boolean", isCancelled: "boolean",
} as const;

export const sharedCalendarReads: readonly ReadContract[] = [
  defineRead({
    ...primary, op: "calendar.shared.primary", path, operationId: "users.GetCalendar", documentation: "calendar-get", paging: "single",
    fields: { id: "id", name: "string", canViewPrivateItems: "boolean" }, produces: { field: "id", kind: "calendar.sharedPrimary" },
    label: { en: "Check a shared primary calendar", es: "Consultar un calendario principal compartido", ja: "共有された既定の予定表を確認" },
    terms: "delegated shared primary calendar access private items calendario principal delegado acceso privados 共有 代理 既定の予定表 非公開",
    description: "Check a member’s shared primary calendar name and whether Outlook allows private item access. Private events remain excluded here.",
  }),
  defineRead({
    ...events, op: "calendar.shared.events", path: path + "/events", operationId: "users.calendar.ListEvents",
    documentation: "calendar-list-events", paging: "page", fields: summary, produces: { field: "id", kind: "calendar.sharedEvent" },
    label: { en: "List events on a shared primary calendar", es: "Ver eventos del calendario principal compartido", ja: "共有された既定の予定表のイベントを一覧表示" },
    terms: "shared delegated calendar events series calendario compartido delegado eventos series 共有予定表 イベント 定期的な予定",
    description: "Read visible subjects and times for events and series on a member’s shared primary calendar. Private, personal and confidential events are omitted.",
  }),
  defineRead({
    ...events, op: "calendar.shared.event", path: path + "/events/{event-id}", operationId: "users.calendar.GetEvents",
    documentation: "event-get", paging: "single", args: { ...events.args, eventId: "id" }, ids: { ...events.ids, "event-id": "eventId" },
    consumes: { ...events.consumes, eventId: { kind: "calendar.sharedEvent", from: ["calendar.shared.events"], parents: ["userId", "calendarId"] } },
    example: { ...events.example, eventId: "Event=" },
    fields: { ...summary, showAs: "string", originalStart: { optional: { nullable: "string" } } },
    label: { en: "Read one shared calendar event", es: "Consultar un evento del calendario compartido", ja: "共有予定表のイベントを確認" },
    terms: "shared calendar event details availability calendario compartido detalles de evento disponibilidad 共有予定表 イベント 詳細 空き時間",
    description: "Read one listed event’s subject, times and availability on a member’s shared primary calendar. Private, personal and confidential events are excluded.",
  }),
];

const dates = { startDateTime: "dateTime", endDateTime: "dateTime" } as const;
const day = { startDateTime: "2030-02-04T00:00:00Z", endDateTime: "2030-02-05T00:00:00Z" };
const range = {
  ...events, paging: "page", calendarWindow: true,
  fields: { subject: { nullable: "string" }, start: time, end: time, type: "string", isAllDay: "boolean",
    isCancelled: "boolean", originalStart: { optional: { nullable: "string" } } },
} as const;

// These summary views cannot issue references for detail reads or writes.
export const pendingSharedCalendarReads: readonly ReadContract[] = [
  defineRead({
    ...range, op: "calendar.shared.view", path: path + "/calendarView", operationId: "users.calendar.ListCalendarView",
    documentation: "calendar-list-calendarview", args: { ...events.args, ...dates }, example: { ...events.example, ...day },
    label: { en: "View a shared primary calendar by date", es: "Ver por fecha el calendario principal compartido", ja: "共有された既定の予定表を期間で表示" },
    terms: "shared calendar by date range occurrences calendario compartido por fecha período 共有予定表 期間 日付",
    description: "View subjects and times for up to 31 days on a member’s shared primary calendar. Private, personal and confidential events are omitted.",
  }),
  defineRead({
    ...range, op: "calendar.shared.instances", path: path + "/events/{event-id}/instances",
    operationId: "users.calendar.events.ListInstances", documentation: "event-list-instances",
    ids: { ...events.ids, "event-id": "eventId" }, args: { ...events.args, eventId: "id", ...dates },
    consumes: { ...events.consumes, eventId: { kind: "calendar.sharedEvent", from: ["calendar.shared.events"], parents: ["userId", "calendarId"] } },
    example: { ...events.example, eventId: "Event=", ...day },
    label: { en: "List occurrences of a shared calendar series", es: "Ver las instancias de una serie del calendario compartido", ja: "共有予定表の定期的な予定を一覧表示" },
    terms: "shared calendar series occurrences exceptions series del calendario compartido excepciones 共有予定表 繰り返し 例外",
    description: "View occurrences and exceptions for one listed series on a member’s shared primary calendar for up to 31 days. Private, personal and confidential events are omitted.",
  }),
];
