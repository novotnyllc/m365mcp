import { boundedText } from "@m365mcp/broker/src/body.ts";
import { z } from "zod";
import { calendarWindow, reminderLiteral } from "./calendar-guard.ts";
import { requireState, subject } from "./calendar-event.ts";
import { effectReceipt } from "./effect-receipt.ts";
import type { EffectOutcome } from "./effects.ts";
import { id, object } from "./mail.ts";

export const reminderEventFields = ["id", "subject", "start", "end", "changeKey", "isReminderOn",
  "isDraft", "isCancelled", "isAllDay", "type", "seriesMasterId", "recurrence"];
export const reminderFields = ["eventId", "eventSubject", "eventStartTime", "eventEndTime", "reminderFireTime", "changeKey"];

function instant(raw: unknown) {
  requireState(object(raw) && raw.timeZone === "UTC" && typeof raw.dateTime === "string" &&
    /^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d{1,3}0{0,4})?$/.test(raw.dateTime) &&
    z.iso.datetime().safeParse(raw.dateTime + "Z").success);
  return new Date(raw.dateTime + "Z").toISOString();
}

type Row = Record<string, unknown>;

// Reminder versions belong to the reminder, independently of the event ETag.
// The view has no documented event filter. Never infer uniqueness across a partial page.
export async function inspectReminder(event: Row, header: string | null, eventId: string, proposed: string | undefined,
  lookup: (range: string) => Promise<Row>) {
  const tag = event["@odata.etag"] ?? header;
  requireState(typeof tag === "string" && /^(W\/)?"[!#-~]{1,512}"$/.test(tag) && (header === null || header === tag));
  requireState(event.id === eventId && subject.safeParse(event.subject).success && event.type === "singleInstance" &&
    event.seriesMasterId == null && event.recurrence === null && event.isReminderOn === true && event.isDraft === false &&
    event.isCancelled === false && event.isAllDay === false && typeof event.changeKey === "string" &&
    event.changeKey.length > 0 && event.changeKey.length <= 512);
  const start = instant(event.start), end = instant(event.end);
  const deadline = Date.parse(proposed ?? start);
  requireState(start < end && Date.now() < deadline && (!proposed || deadline < Date.parse(start)));
  const startDateTime = new Date(Date.parse(start) - 60000).toISOString();
  const endDateTime = new Date(Date.parse(end) + 60000).toISOString();
  calendarWindow({ startDateTime, endDateTime }, true);
  const page = await lookup("startDateTime='" + reminderLiteral(startDateTime) + "',endDateTime='" + reminderLiteral(endDateTime) + "'");
  requireState(Array.isArray(page.value) && page.value.length <= 10 && !Object.hasOwn(page, "@odata.nextLink") &&
    !Object.hasOwn(page, "@odata.deltaLink") && (!Object.hasOwn(page, "@odata.count") || page["@odata.count"] === page.value.length));
  const matches = page.value.filter(row => {
    requireState(object(row) && typeof row.eventId === "string" && id.test(row.eventId));
    return row.eventId === eventId;
  });
  const [item] = matches;
  requireState(matches.length === 1 && object(item) && item.eventSubject === event.subject &&
    instant(item.eventStartTime) === start && instant(item.eventEndTime) === end &&
    typeof item.changeKey === "string" && item.changeKey.length > 0 && item.changeKey.length <= 512);
  const fire = instant(item.reminderFireTime);
  const recheck = () => {
    const now = Date.now();
    requireState(Date.parse(fire) <= now && now < deadline);
  };
  recheck();
  const fields = [
    { label: "Event ID", value: eventId },
    { label: "Subject", value: String(event.subject) },
    { label: "Scope", value: "Single event" },
    { label: "Current time in UTC", value: start + " – " + end },
    { label: "Reminder time in UTC", value: fire },
    ...(proposed ? [{ label: "New reminder time in UTC", value: proposed }] : []),
    { label: "Reminder check", value: "The scheduled time has passed. Outlook does not confirm whether a notification appeared." },
    { label: "Notices", value: "None" },
    { label: "Version check", value: "Outlook may change after the final check. The service may ignore a conditional request." },
  ];
  return { tag, fields, deadline, recheck, eventVersion: event.changeKey, reminderVersion: item.changeKey };
}

// The reminder actions document an empty 200. It acknowledges the request
// without returning a resource that would prove the changed reminder state.
export async function reminderReceipt(response: Response, url: string): Promise<EffectOutcome> {
  const receipt = await effectReceipt(response, url, 200);
  if (receipt) return receipt;
  const length = response.headers.get("Content-Length");
  if (response.bodyUsed || (length !== null && length !== "0") || ["Transfer-Encoding", "Content-Range", "Content-Encoding", "Trailer"]
    .some(name => response.headers.has(name))) {
    void response.body?.cancel().catch(() => {});
    return { status: "Unknown" };
  }
  if (response.body && await boundedText(response, 1) !== "") return { status: "Unknown" };
  return { status: "Accepted" };
}
