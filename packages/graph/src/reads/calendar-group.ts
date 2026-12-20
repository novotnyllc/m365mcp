import { groupCalendarSpecs } from "../calendar-group.ts";
import { defineRead, type ReadContract } from "../contracts.ts";

const labels: Record<string, readonly [string, string, string, string]> = {
  primary: ["Check a Microsoft 365 group’s calendar", "Consultar el calendario de un grupo de Microsoft 365", "Microsoft 365 グループの予定表を確認",
    "Read the name and color of a calendar in a group you belong to directly."],
  view: ["View group events by date", "Ver eventos del grupo por fecha", "グループの予定を期間で確認",
    "Check subjects, times, occurrences and exceptions for up to 31 days on your group’s default calendar."],
  events: ["List events in a group mailbox", "Ver eventos del buzón de un grupo", "グループのメールボックスで予定を一覧表示",
    "List event subjects and times in a group mailbox."],
  event: ["Check an event in a group mailbox", "Consultar un evento del buzón de un grupo", "グループのメールボックスの予定を確認",
    "Check the recurrence and availability of an event listed in the group mailbox."],
  defaultEvents: ["List events on a group’s default calendar", "Ver eventos del calendario predeterminado de un grupo", "グループの既定の予定表の予定を一覧表示",
    "List subjects and times on a group’s default calendar."],
  defaultEvent: ["Check an event on a group’s default calendar", "Consultar un evento del calendario predeterminado del grupo", "グループの既定の予定表の予定を確認",
    "Check recurrence and availability for one listed event on a group’s default calendar."],
};

export const groupCalendarReads: readonly ReadContract[] = Object.freeze(groupCalendarSpecs().map(spec => {
  const text = labels[spec.op.slice("calendar.membership.".length)];
  if (!text) throw new Error("Missing group calendar label");
  const [en, es, ja, description] = text;
  return defineRead({
    ...spec, topic: "calendar.membership", source: "Calendar", label: { en, es, ja }, terms: [en, es, ja].join(" "),
    description: description + (spec.documentation === "calendar-get" ? "" : " Only normal-sensitivity events are shown.") +
      " Requires direct membership and separate permission to read Microsoft 365 groups.",
    example: { groupId: "11111111-1111-4111-8111-111111111111", ...("eventId" in spec.args && { eventId: "EventA=" }),
      ...("calendarWindow" in spec && { startDateTime: "2030-01-07T00:00:00Z", endDateTime: "2030-01-08T00:00:00Z" }) },
  });
}));
