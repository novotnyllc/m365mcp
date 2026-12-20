import { calendarDeltaSpecs } from "../calendar-delta.ts";
import { defineRead, type ReadContract } from "../contracts.ts";

const labels = {
  calendars: ["Track changes to my calendar list", "Seguir cambios en mi lista de calendarios", "自分の予定表一覧の変更を追跡",
    "Track calendar names, colors and removals in your mailbox."],
  mailboxEvents: ["Track event times across my mailbox", "Seguir cambios en los horarios de todo mi buzón", "自分のメールボックス全体で予定の日時変更を追跡",
    "Track single event and series times across all calendars in your mailbox."],
  defaultEvents: ["Track event times on my default calendar", "Seguir cambios de horario en mi calendario predeterminado", "既定の予定表の日時変更を追跡",
    "Track single event and series times on your default calendar."],
  namedEvents: ["Track event times on another calendar I own", "Seguir cambios de horario en otro calendario propio", "自分の他の予定表の日時変更を追跡",
    "Track single event and series times on another calendar you own."],
  groupedEvents: ["Track event times on my calendar in a group", "Seguir cambios de horario en mi calendario de un grupo", "グループ内の自分の予定表の日時変更を追跡",
    "Track single event and series times on a calendar you own in the selected calendar group."],
  view: ["Track changes in my default calendar by date", "Seguir cambios por fecha en mi calendario predeterminado", "既定の予定表の変更を期間で追跡",
    "Track subjects, times, occurrences and exceptions on your default calendar for up to 31 days."],
  namedView: ["Track changes by date on another calendar I own", "Seguir cambios por fecha en otro calendario propio", "自分の他の予定表の変更を期間で追跡",
    "Track subjects, times, occurrences and exceptions on another calendar you own for up to 31 days."],
} as const;

export const calendarDeltaReads: readonly ReadContract[] = Object.freeze(calendarDeltaSpecs().map(({ key, descriptor }) => {
  const [en, es, ja, description] = labels[key];
  const range = key === "view" || key === "namedView";
  const self = descriptor.target === "users";
  const label = self ? { en: en + " (signed-in user ID)", es: es + " (id. del usuario actual)", ja: ja + "（サインイン中のユーザー ID）" }
    : { en, es, ja };
  return defineRead({
    ...descriptor, label,
    description: description + (range ? " A removal may be outside the view and does not establish deletion." : "") +
      " Use cursor for another page and deltaCursor for a new round. Markers match only within this ten-minute chain.",
    terms: [en, es, ja, "delta changes seguimiento cambios 変更 差分"].join(" "),
    example: {
      ...(key === "groupedEvents" && { calendarGroupId: "GroupA=" }),
      ...(key === "namedView" || key === "namedEvents" || key === "groupedEvents" ? { calendarId: "CalendarA=" } : {}),
      ...(range && { startDateTime: "2030-02-04T00:00:00Z", endDateTime: "2030-02-05T00:00:00Z" }),
    },
  });
}));
