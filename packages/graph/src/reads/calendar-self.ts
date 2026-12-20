import { selfCalendarSpecs } from "../calendar-self.ts";
import { defineRead, type ReadContract } from "../contracts.ts";

type Labels = readonly [string, string, string, string];
// v1.0 resources/calendarpermission.md limits list/get to the owner and
// specifies an empty list for recipients and delegates. The event reference
// establishes mailbox selection, not ownership or organizer status.
const ownership = " Microsoft returns permissions only to the calendar owner. Display names may include email addresses.";
const list = "List recipient and delegate display names, roles and organization status";
const detail = "Check one listed display name, current and available roles, organization status and whether access can be removed";
const labels: Record<string, Labels> = {
  eventPermissions: ["List access to the calendar containing my event", "Ver el acceso al calendario de mi evento", "自分の予定がある予定表の共有先を一覧表示",
    list + " on the calendar containing the selected event." + ownership],
  eventPermission: ["Check access to my event’s calendar", "Consultar un permiso del calendario de mi evento", "自分の予定がある予定表の共有権限を確認",
    detail + " on the calendar containing the same event." + ownership],
  permissions: ["List access to my default calendar", "Ver quién tiene acceso a mi calendario predeterminado", "自分の既定の予定表の共有先を一覧表示",
    list + " on your default calendar." + ownership],
  permission: ["Check a default calendar sharing role", "Consultar un permiso de mi calendario predeterminado", "既定の予定表の共有権限を確認",
    detail + " on your default calendar." + ownership],
  reminders: ["View my reminder times", "Consultar las horas de mis recordatorios", "自分の通知時刻を確認",
    "Read event subjects, times and reminder times for up to 31 days. Supply UTC dates ending in Z. No action references are issued."],
  groups: ["List my calendar groups", "Ver mis grupos de calendarios", "自分の予定表グループを一覧表示", "List the names of your calendar groups."],
  group: ["Check my calendar group", "Consultar mi grupo de calendarios", "自分の予定表グループを確認", "Check the name of a listed calendar group."],
  groupCalendars: ["List my other calendars in a group", "Ver mis otros calendarios de un grupo", "グループ内の自分の他の予定表を一覧表示",
    "List non-default calendars you created and can share in the selected group."],
  groupCalendar: ["Check my calendar in a group", "Consultar mi calendario de un grupo", "グループ内の自分の予定表を確認",
    "Check the name and color of your listed calendar in the selected group."],
  calendars: ["List my other calendars", "Ver mis otros calendarios", "自分の他の予定表を一覧表示",
    "List non-default calendars you created and can share."],
  calendar: ["Check another calendar I own", "Consultar otro calendario propio", "自分の他の予定表を確認",
    "Check the name and color of a listed calendar you own."],
  primary: ["Check my default calendar", "Consultar mi calendario predeterminado", "自分の既定の予定表を確認",
    "Read the name and color of your default calendar."],
  view: ["View events by date", "Ver eventos por fecha", "期間内の予定を確認",
    "View single events, occurrences and exceptions for up to 31 days."],
  events: ["List events", "Ver eventos", "予定の一覧", "List subjects and times for single events and series masters."],
  event: ["Check an event", "Consultar un evento", "予定の詳細",
    "Read recurrence, reminders and your response for a listed event."],
  instances: ["List occurrences and exceptions", "Ver repeticiones y excepciones", "繰り返しの予定と例外を確認",
    "List occurrences and exceptions of one series for up to 31 days. Canceled occurrences are omitted."],
  attachments: ["List event attachments", "Ver archivos adjuntos del evento", "予定の添付ファイルを一覧表示",
    "List attachment names, types, sizes and inline status for a listed event. Contents are excluded."],
};
const targets: Record<string, readonly [string, string, string]> = {
  mailbox: ["My mailbox", "Mi buzón", "自分のメールボックス"],
  default: ["My default calendar", "Mi calendario predeterminado", "自分の既定の予定表"],
  named: ["Another calendar I own", "Otro calendario propio", "自分の他の予定表"],
  grouped: ["My calendar in a group", "Mi calendario de un grupo", "グループ内の自分の予定表"],
};
const example = { permissionId: "RoleA=", calendarGroupId: "GroupA=", calendarId: "CalendarA=", eventId: "EventA=",
  startDateTime: "2030-01-07T00:00:00Z", endDateTime: "2030-01-08T00:00:00Z" };

export const selfCalendarReads: readonly ReadContract[] = Object.freeze(selfCalendarSpecs().map(spec => {
  const key = spec.op.split(".").at(-1) ?? "";
  const text = labels[key];
  if (!text) throw new Error("Missing calendar label");
  const prefix = spec.op === "calendar.mailbox.view"
    ? ["My mailbox’s default calendar", "Calendario predeterminado de mi buzón", "自分のメールボックスの既定の予定表"]
    : targets[spec.op === "calendar.self.view" ? "default" : spec.op.split(".").at(-2) ?? ""];
  const self = spec.target === "users";
  const preview = spec.version === "beta";
  const label = {
    en: (prefix ? prefix[0] + " — " : "") + text[0] + (self ? " (signed-in user ID)" : "") + (preview ? " (preview)" : ""),
    es: (prefix ? prefix[1] + " — " : "") + text[1] + (self ? " (id. del usuario actual)" : "") + (preview ? " (versión preliminar)" : ""),
    ja: (prefix ? prefix[2] + "の" : "") + text[2] + (self ? "（サインイン中のユーザー ID）" : "") + (preview ? "（プレビュー）" : ""),
  };
  return defineRead({
    ...spec, label, description: text[3] + (self ? " Limited to the signed-in user’s object ID." : ""),
    terms: Object.values(label).join(" "),
    example: Object.fromEntries(Object.entries(example).filter(([name]) => "args" in spec && Object.hasOwn(spec.args, name))),
  });
}));
