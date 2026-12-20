import { reminderPath, reminderSource } from "../calendar-guard.ts";
import { defineRead, type ReadContract } from "../contracts.ts";

const read = {
  source: "Calendar", revision: "1", effect: "read", version: "v1.0", target: "me",
  method: "GET", paging: "page", scope: "Calendars.ReadBasic", topic: "calendar.personal",
} as const;
const group = { ...read, topic: "calendar.groups" } as const;
const inGroup = {
  args: { calendarGroupId: "id" }, ids: { "calendarGroup-id": "calendarGroupId" },
  consumes: { calendarGroupId: { kind: "calendar.group", from: ["calendar.groups.list"] } },
  example: { calendarGroupId: "GroupA=" },
} as const;
const inCalendar = {
  args: { calendarId: "id" }, ids: { "calendar-id": "calendarId" },
  consumes: { calendarId: { kind: "calendar.owned", from: ["calendar.personal.calendars"] } },
  example: { calendarId: "CalendarA=" },
} as const;
const defaultEvent = {
  args: { eventId: "id" }, ids: { "event-id": "eventId" },
  consumes: { eventId: { kind: "calendar.defaultEvent", from: ["calendar.personal.events", "calendar.personal.view"] } },
  example: { eventId: "EventA=" },
} as const;
const namedEvent = {
  args: { ...inCalendar.args, eventId: "id" }, ids: { ...inCalendar.ids, "event-id": "eventId" },
  consumes: { ...inCalendar.consumes,
    eventId: { kind: "calendar.namedEvent", from: ["calendar.personal.namedEvents", "calendar.personal.namedView"], parents: ["calendarId"] } },
  example: { ...inCalendar.example, eventId: "EventB=" },
} as const;
const groupCalendar = {
  args: { ...inGroup.args, calendarId: "id" }, ids: { ...inGroup.ids, "calendar-id": "calendarId" },
  consumes: { ...inGroup.consumes,
    calendarId: { kind: "calendar.groupOwned", from: ["calendar.groups.calendars"], parents: ["calendarGroupId"] } },
  example: { ...inGroup.example, calendarId: "CalendarG=" },
} as const;
const groupEvent = {
  args: { ...groupCalendar.args, eventId: "id" }, ids: { ...groupCalendar.ids, "event-id": "eventId" },
  consumes: { ...groupCalendar.consumes,
    eventId: { kind: "calendar.groupEvent", from: ["calendar.groups.events", "calendar.groups.view"], parents: ["calendarGroupId", "calendarId"] } },
  example: { ...groupCalendar.example, eventId: "EventG=" },
} as const;
const dates = { startDateTime: "dateTime", endDateTime: "dateTime" } as const;
const day = { startDateTime: "2030-01-07T00:00:00Z", endDateTime: "2030-01-08T00:00:00Z" };
const time = { dateTime: "string", timeZone: "string" } as const;
const recurrence = {
  pattern: {
    type: "string", interval: "number", daysOfWeek: { optional: ["string"] }, firstDayOfWeek: { optional: "string" },
    dayOfMonth: { optional: "number" }, month: { optional: "number" }, index: { optional: "string" },
  },
  range: {
    type: "string", startDate: "string", endDate: { optional: { nullable: "string" } }, numberOfOccurrences: { optional: "number" },
    recurrenceTimeZone: { optional: { nullable: "string" } },
  },
} as const;
const summary = {
  id: "id", subject: { nullable: "string" }, start: time, end: time, type: "string", isAllDay: "boolean", isCancelled: "boolean",
} as const;
const detail = {
  ...summary, showAs: "string", responseStatus: { response: "string" }, isOrganizer: "boolean",
  isReminderOn: "boolean", reminderMinutesBeforeStart: "number", recurrence: { nullable: recurrence },
} as const;
const occurrence = { ...summary, originalStart: { optional: { nullable: "string" } } } as const;
const calendar = { id: "id", name: "string", color: "string" } as const;
const groupFields = { id: "id", name: "string" } as const;
const primary = { field: "id", kind: "calendar.defaultEvent" };
const named = { field: "id", kind: "calendar.namedEvent" };
const namedPath = "/me/calendars/{calendar-id}";
const groupPath = "/me/calendarGroups/{calendarGroup-id}";

const groupedPath = groupPath + "/calendars/{calendar-id}";
const grouped = { field: "id", kind: "calendar.groupEvent" };
const attachments = {
  documentation: "event-list-attachments", scope: "Calendars.Read",
  fields: { name: "string", contentType: { nullable: "string" }, size: "number", isInline: "boolean" },
  terms: "event meeting attachments files adjuntos de evento reunión archivos 予定 会議 添付ファイル",
} as const;

function place(type: "room" | "roomlist" | "workspace") {
  const path = "/places/microsoft.graph." + type;
  return { ...read, target: "places", path, scope: "Place.Read.All", topic: "calendar.places",
    documentation: "place-list", operationId: "v1.0:api/place-list.md#GET " + path, example: {} };
}
const placeName = { displayName: "string", emailAddress: { nullable: "string" } } as const;
const facility = { ...placeName, capacity: { nullable: "number" }, isWheelChairAccessible: { nullable: "boolean" } } as const;

export const reminderView = defineRead({
  ...read, op: "calendar.personal.reminders", path: reminderPath, operationId: reminderSource,
  documentation: "user-reminderview", calendarWindow: true, args: dates, example: day, skipSelect: true, skipTop: true,
  fields: { eventId: "id", eventSubject: { nullable: "string" }, eventStartTime: time, eventEndTime: time, reminderFireTime: time },
  produces: { field: "eventId", kind: "calendar.reminderEvent" },
  label: { en: "View calendar reminders", es: "Ver recordatorios del calendario", ja: "予定表のリマインダーを確認" },
  description: "List event subjects, times and scheduled reminder times for up to 31 days. Supply UTC times ending in Z. Use a shorter range for more than ten results.",
  terms: "calendar reminders alerts notification times recordatorios del calendario avisos horarios 予定表 通知 リマインダー 時刻",
});

export const pendingCalendarReads: readonly ReadContract[] = [reminderView];

export const reads: readonly ReadContract[] = [
  defineRead({
    ...group, op: "calendar.groups.list", path: "/me/calendarGroups", operationId: "me.ListCalendarGroups",
    documentation: "user-list-calendargroups", fields: groupFields, produces: { field: "id", kind: "calendar.group" },
    label: { en: "List calendar groups", es: "Ver grupos de calendarios", ja: "予定表グループを一覧表示" },
    description: "List names of calendar groups in your mailbox.", terms: "calendar groups grupos de calendarios 予定表グループ", example: {},
  }),
  defineRead({
    ...group, ...inGroup, op: "calendar.groups.get", path: groupPath, operationId: "me.GetCalendarGroups",
    documentation: "calendargroup-get", fields: groupFields, paging: "single",
    label: { en: "Get a calendar group", es: "Consultar un grupo de calendarios", ja: "予定表グループを確認" },
    description: "Check the current name of one calendar group you listed.", terms: "calendar group grupo de calendarios 予定表グループ",
  }),
  defineRead({
    ...group, ...inGroup, op: "calendar.groups.calendars", path: groupPath + "/calendars", operationId: "me.calendarGroups.ListCalendars",
    documentation: "calendargroup-list-calendars", fields: calendar, calendarShared: false,
    produces: { field: "id", kind: "calendar.groupOwned" },
    label: { en: "List your other calendars in a group", es: "Ver tus otros calendarios de un grupo", ja: "グループ内の自分の他の予定表を一覧表示" },
    description: "List non-default calendars you created and can share in one of your calendar groups.",
    terms: "owned calendars in group calendarios propios en grupo グループ内 自分の予定表",
  }),
  defineRead({
    ...group, ...groupCalendar, op: "calendar.groups.calendar", path: groupedPath, operationId: "me.calendarGroups.GetCalendars",
    documentation: "calendar-get", fields: calendar, paging: "single",
    label: { en: "Check your calendar in a group", es: "Consultar tu calendario de un grupo", ja: "グループ内の自分の予定表を確認" },
    description: "Read the name and color of an additional calendar you listed in this group.",
    terms: "calendar group color color de calendario en grupo 予定表グループ 色",
  }),
  defineRead({
    ...group, ...groupCalendar, op: "calendar.groups.events", path: groupedPath + "/events", operationId: "me.calendarGroups.calendars.ListEvents",
    documentation: "user-list-events", fields: summary, produces: grouped,
    label: { en: "List events on your calendar in a group", es: "Ver eventos de tu calendario en un grupo", ja: "グループ内の自分の予定表のイベントを一覧表示" },
    description: "List individual events and series masters on an additional calendar you own in a calendar group.",
    terms: "events in calendar group eventos en grupo de calendarios 予定表グループ イベント",
  }),
  defineRead({
    ...group, ...groupEvent, revision: "2", op: "calendar.groups.event", path: groupedPath + "/events/{event-id}", operationId: "me.calendarGroups.calendars.GetEvents",
    documentation: "event-get", fields: detail, paging: "single",
    label: { en: "Read event details in a calendar group", es: "Consultar un evento en un grupo de calendarios", ja: "予定表グループ内の予定を確認" },
    description: "Read recurrence, reminders and your response to a listed event on your calendar in this group.",
    terms: "calendar group event recurrence grupo de calendarios evento repetición 予定表グループ 定期的な予定",
  }),
  defineRead({
    ...group, ...groupCalendar, op: "calendar.groups.view", path: groupedPath + "/calendarView",
    operationId: "me.calendarGroups.calendars.ListCalendarView", documentation: "calendar-list-calendarview", calendarWindow: true,
    args: { ...groupCalendar.args, ...dates }, example: { ...groupCalendar.example, ...day }, fields: occurrence, produces: grouped,
    label: { en: "View your calendar in a group by date", es: "Ver por fecha tu calendario de un grupo", ja: "日付でグループ内の自分の予定表を表示" },
    description: "View events, occurrences and exceptions over up to 31 days on your calendar in this group.",
    terms: "agenda calendar group by date grupo de calendarios por fecha 予定表グループ 日付",
  }),
  defineRead({
    ...group, ...groupEvent, op: "calendar.groups.instances", path: groupedPath + "/events/{event-id}/instances",
    operationId: "me.calendarGroups.calendars.events.ListInstances", documentation: "event-list-instances", calendarWindow: true,
    args: { ...groupEvent.args, ...dates }, example: { ...groupEvent.example, ...day }, fields: occurrence,
    produces: { field: "id", kind: "calendar.groupInstance" },
    label: { en: "List series instances in a calendar group", es: "Ver instancias de una serie en un grupo de calendarios", ja: "予定表グループ内の繰り返しと例外を表示" },
    description: "List occurrences and exceptions of one series on your calendar in this group over up to 31 days. Canceled occurrences are omitted.",
    terms: "calendar group instances exceptions grupo de calendarios instancias excepciones 予定表グループ 定期的な予定 例外",
  }),
  defineRead({
    ...read, op: "calendar.personal.default", path: "/me/calendar", operationId: "me.GetCalendar",
    documentation: "calendar-get", fields: calendar, paging: "single", revision: "2",
    produces: { field: "id", kind: "calendar.default" },
    label: { en: "Get default calendar", es: "Ver calendario predeterminado", ja: "既定の予定表を確認" },
    description: "Read the name and color of your default calendar.", terms: "primary calendar calendario principal 既定の予定表", example: {},
  }),
  defineRead({
    ...read, op: "calendar.personal.calendars", path: "/me/calendars", operationId: "me.ListCalendars",
    documentation: "user-list-calendars", fields: calendar, calendarShared: false, produces: { field: "id", kind: "calendar.owned" },
    label: { en: "List your other calendars", es: "Ver tus otros calendarios", ja: "自分の他の予定表を一覧表示" },
    description: "List non-default calendars that you created and can share.", terms: "named calendars calendarios propios 自分の予定表", example: {},
  }),
  defineRead({
    ...read, ...inCalendar, op: "calendar.personal.calendar", path: namedPath, operationId: "me.GetCalendars",
    documentation: "calendar-get", fields: calendar, paging: "single",
    label: { en: "Get one of your other calendars", es: "Consultar otro calendario propio", ja: "自分の他の予定表を確認" },
    description: "Check the name and color of an additional calendar you listed.", terms: "calendar color calendario color 予定表 色",
  }),
  defineRead({
    ...read, ...inGroup, version: "beta", revision: "2", topic: "calendar.shared", op: "calendar.shared.calendars",
    path: groupPath + "/calendars", operationId: "me.calendarGroups.ListCalendars", documentation: "calendargroup-list-calendars",
    scope: "Calendars.Read.Shared", calendarShared: true, matchArgs: { calendarGroupId: "calendarGroupId" },
    fields: { ...calendar, sharingLevel: "string", canEdit: "boolean", canViewPrivateItems: "boolean" },
    produces: { field: "id", kind: "calendar.sharedCopy" },
    label: { en: "List shared calendars in a group", es: "Ver calendarios compartidos en un grupo", ja: "グループ内の共有予定表を一覧表示" },
    description: "Check Outlook event visibility, private item access and edit permission for each shared calendar in a group. No events are read or changed.",
    terms: "shared calendar visibility private items edit permission calendario compartido visibilidad privados permiso edición 共有予定表 公開範囲 非公開 編集権限",
  }),
  defineRead({
    ...read, op: "calendar.personal.events", path: "/me/calendar/events", operationId: "me.calendar.ListEvents",
    documentation: "user-list-events", fields: summary, produces: primary,
    label: { en: "List default calendar events", es: "Ver eventos del calendario predeterminado", ja: "既定の予定表のイベントを一覧表示" },
    description: "List subjects and times of individual events and series masters in your default calendar.",
    terms: "events series meetings eventos series reuniones イベント 定期的な予定", example: {},
  }),
  defineRead({
    ...read, ...inCalendar, op: "calendar.personal.namedEvents", path: namedPath + "/events", operationId: "me.calendars.ListEvents",
    documentation: "user-list-events", fields: summary, produces: named,
    label: { en: "List events in another calendar you own", es: "Ver eventos de otro calendario propio", ja: "自分の他の予定表のイベントを一覧表示" },
    description: "List subjects and times of individual events and series masters in one additional calendar you own.",
    terms: "named calendar series eventos calendario propio 予定表 イベント 一覧",
  }),
  defineRead({
    ...read, ...defaultEvent, op: "calendar.personal.event", path: "/me/calendar/events/{event-id}",
    operationId: "me.calendar.GetEvents", documentation: "event-get", fields: detail, paging: "single",
    label: { en: "Read default event details", es: "Consultar un evento del calendario predeterminado", ja: "既定の予定の詳細を確認" },
    description: "Read recurrence, availability, reminder settings and your response for a listed default calendar event.",
    terms: "event details recurrence reminder repetición recordatorio respuesta 定期的な予定 通知 返信",
  }),
  defineRead({
    ...read, ...namedEvent, op: "calendar.personal.namedEvent", path: namedPath + "/events/{event-id}",
    operationId: "me.calendars.GetEvents", documentation: "event-get", fields: detail, paging: "single",
    label: { en: "Read another calendar’s event details", es: "Consultar un evento de otro calendario propio", ja: "自分の他の予定表の予定を確認" },
    description: "Read recurrence, availability, reminder settings and your response for one listed event in an additional calendar you own.",
    terms: "event recurrence calendar reminder evento repetición calendario propio 定期的な予定 通知",
  }),
  defineRead({
    ...read, op: "calendar.personal.view", path: "/me/calendar/calendarView", operationId: "me.calendar.ListCalendarView",
    documentation: "calendar-list-calendarview", calendarWindow: true, args: dates, example: day, fields: occurrence, produces: primary,
    label: { en: "View your default calendar by date", es: "Ver agenda predeterminada por fecha", ja: "日付で既定の予定表を表示" },
    description: "View default calendar events, occurrences and exceptions over up to 31 days.",
    terms: "agenda calendar view date range agenda por fecha 予定表 期間",
  }),
  defineRead({
    ...read, ...inCalendar, op: "calendar.personal.namedView", path: namedPath + "/calendarView", operationId: "me.calendars.ListCalendarView",
    documentation: "calendar-list-calendarview", calendarWindow: true, args: { ...inCalendar.args, ...dates },
    example: { ...inCalendar.example, ...day }, fields: occurrence, produces: named,
    label: { en: "View another calendar you own by date", es: "Ver otro calendario propio por fecha", ja: "日付で自分の他の予定表を表示" },
    description: "View events, occurrences and exceptions over up to 31 days in an additional calendar you own.",
    terms: "calendar view date agenda calendario por fecha 予定表 日付",
  }),
  defineRead({
    ...read, ...defaultEvent, op: "calendar.personal.instances", path: "/me/calendar/events/{event-id}/instances",
    operationId: "me.calendar.events.ListInstances", documentation: "event-list-instances", calendarWindow: true,
    args: { ...defaultEvent.args, ...dates }, example: { ...defaultEvent.example, ...day }, fields: occurrence,
    produces: { field: "id", kind: "calendar.defaultInstance" },
    label: { en: "List default calendar series instances", es: "Ver instancias de una serie predeterminada", ja: "既定の予定表の繰り返しと例外を表示" },
    description: "List occurrences and exceptions of one default calendar series over up to 31 days. Canceled occurrences are omitted.",
    terms: "recurrence instances exceptions serie instancias excepciones 定期的な予定 例外",
  }),
  defineRead({
    ...read, ...namedEvent, op: "calendar.personal.namedInstances", path: namedPath + "/events/{event-id}/instances",
    operationId: "me.calendars.events.ListInstances", documentation: "event-list-instances", calendarWindow: true,
    args: { ...namedEvent.args, ...dates }, example: { ...namedEvent.example, ...day }, fields: occurrence,
    produces: { field: "id", kind: "calendar.namedInstance" },
    label: { en: "List series instances in another calendar you own", es: "Ver instancias de una serie en otro calendario propio", ja: "自分の他の予定表の繰り返しと例外を表示" },
    description: "List occurrences and exceptions over up to 31 days for one series in an additional calendar you own. Canceled occurrences are omitted.",
    terms: "recurrence instances exceptions serie instancias excepciones 定期的な予定 例外",
  }),
  defineRead({
    ...read, ...defaultEvent, ...attachments, op: "calendar.personal.attachments", path: "/me/calendar/events/{event-id}/attachments",
    operationId: "me.calendar.events.ListAttachments",
    label: { en: "List default event attachments", es: "Ver adjuntos de un evento predeterminado", ja: "既定の予定表の予定の添付ファイルを一覧表示" },
    description: "Read attachment names, types, sizes and inline status for a default calendar event. File contents are omitted.",
  }),
  defineRead({
    ...read, ...namedEvent, ...attachments, op: "calendar.personal.namedAttachments", path: namedPath + "/events/{event-id}/attachments",
    operationId: "me.calendars.events.ListAttachments",
    label: { en: "List event attachments on another calendar", es: "Ver adjuntos de un evento de otro calendario propio", ja: "自分の他の予定表の予定の添付ファイルを一覧表示" },
    description: "Read attachment names, types, sizes and inline status for an event on another calendar you own. File contents are omitted.",
  }),
  defineRead({
    ...group, ...groupEvent, ...attachments, revision: "2", op: "calendar.groups.attachments", path: groupedPath + "/events/{event-id}/attachments",
    operationId: "me.calendarGroups.calendars.events.ListAttachments",
    label: { en: "List event attachments in a calendar group", es: "Ver adjuntos de un evento en un grupo de calendarios", ja: "予定表グループ内の予定の添付ファイルを一覧表示" },
    description: "Read attachment names, types, sizes and inline status for an event on your calendar in this group. File contents are omitted.",
  }),
  defineRead({
    ...read, topic: "calendar.work", op: "calendar.work.visibility", path: "/me/settings/workHoursAndLocations",
    operationId: "me.settings.GetWorkHoursAndLocations", documentation: "workhoursandlocationssetting-get",
    scope: "MailboxSettings.Read", fields: { maxSharedWorkLocationDetails: "string" }, paging: "single", example: {},
    label: { en: "Check work location visibility", es: "Consultar la visibilidad del lugar de trabajo", ja: "勤務場所の公開範囲を確認" },
    description: "Check how much detail about your work location can be shared. No location is returned.",
    terms: "work location sharing privacy privacidad ubicación laboral 勤務場所 共有 プライバシー",
  }),
  defineRead({
    ...place("room"), op: "calendar.places.rooms", fields: facility,
    label: { en: "List meeting rooms", es: "Ver salas de reuniones", ja: "会議室を一覧表示" },
    description: "List meeting room names, email addresses, capacity and wheelchair accessibility in your organization.",
    terms: "conference rooms meeting space capacity salas de reuniones capacidad 会議室 収容人数",
  }),
  defineRead({
    ...place("roomlist"), op: "calendar.places.roomLists", fields: placeName,
    label: { en: "Find room lists", es: "Buscar listas de salas", ja: "会議室リストを検索" },
    description: "List the names and email addresses of your organization’s room lists.",
    terms: "room lists listas de salas 会議室リスト",
  }),
  defineRead({
    ...place("workspace"), op: "calendar.places.workspaces", fields: facility,
    label: { en: "List workspaces", es: "Ver espacios de trabajo", ja: "ワークスペースを一覧表示" },
    description: "List workspace names, email addresses, capacity and wheelchair accessibility in your organization.",
    terms: "office workspaces capacity espacios de trabajo capacidad ワークスペース 収容人数",
  }),
  defineRead({
    ...read, topic: "calendar.availability", op: "calendar.availability.schedule", path: "/me/calendar/getSchedule",
    operationId: "me.calendar.getSchedule", documentation: "calendar-getschedule", method: "POST", schedule: true,
    sideEffectFree: "getSchedule retrieves free/busy slots for the supplied schedules and time range without booking or inviting anyone.",
    args: { schedules: "smtpList", ...dates }, body: { schedules: "schedules", startTime: "startDateTime", endTime: "endDateTime" },
    fields: { scheduleId: "string", availabilityView: "string" }, example: { schedules: ["room@example.org"], ...day },
    label: { en: "Check free and busy times", es: "Consultar disponibilidad", ja: "空き時間を確認" },
    description: "Check half-hour availability for up to five addresses over up to 31 days. No event details are returned.",
    terms: "schedule availability free busy disponibilidad horarios libre ocupado 空き時間 予定あり",
  }),
  defineRead({
    ...read, topic: "calendar.work", op: "calendar.work.occurrences",
    path: "/me/settings/workHoursAndLocations/occurrencesView(startDateTime='{startDateTime}',endDateTime='{endDateTime}')",
    operationId: "me.settings.workHoursAndLocations.occurrencesView", documentation: "workhoursandlocationssetting-occurrencesview",
    scope: "Calendars.Read", calendarWindow: true, args: dates, example: day, fields: { start: time, end: time, workLocationType: "string" },
    label: { en: "View work hours by date", es: "Ver horarios de trabajo por fecha", ja: "日付で勤務時間を表示" },
    description: "Read work hours and location types over up to 31 days. Supply UTC times ending in Z. No building or desk is identified.",
    terms: "work plan hours by date office remote horario laboral por fecha teletrabajo 勤務時間 期間 出社 在宅勤務",
  }),
  defineRead({
    ...read, topic: "calendar.work", op: "calendar.work.recurrences", path: "/me/settings/workHoursAndLocations/recurrences",
    operationId: "me.settings.workHoursAndLocations.ListRecurrences", documentation: "workhoursandlocationssetting-list-recurrences",
    scope: "Calendars.Read", fields: { start: time, end: time, recurrence, workLocationType: "string" }, example: {},
    label: { en: "List recurring work hours", es: "Ver horarios de trabajo recurrentes", ja: "定期的な勤務時間を表示" },
    description: "Read your recurring work schedule and location type without identifying a building or desk.",
    terms: "work plan recurring working hours office remote horario laboral teletrabajo 勤務時間 在宅勤務",
  }),
];
