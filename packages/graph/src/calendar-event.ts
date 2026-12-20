import { z } from "zod";
import { smtp } from "./calendar-guard.ts";
import { GraphError, id, object } from "./mail.ts";

export const eventFields = ["id", "changeKey", "subject", "start", "end", "type", "isAllDay", "isCancelled",
  "isDraft", "hideAttendees", "isOrganizer", "organizer", "attendees", "responseStatus", "location",
  "seriesMasterId", "originalStart", "recurrence"];
export const subject = z.string().min(1).max(200).regex(/^[^\p{Cc}\p{Cf}\p{Cs}\p{Zl}\p{Zp}]+$/u)
  .refine(value => !!value.trim() && value === value.trim() && !/\p{Default_Ignorable_Code_Point}/u.test(value));

export function requireState(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("unavailable");
}

export function roster(value: unknown) {
  requireState(Array.isArray(value) && value.length <= 5);
  const rows = value.map(person => {
    requireState(object(person) && object(person.emailAddress) &&
      (person.type === "required" || person.type === "optional" || person.type === "resource"));
    const address = smtp.safeParse(person.emailAddress.address);
    requireState(address.success);
    return { address: address.data, type: person.type };
  });
  requireState(new Set(rows.map(row => row.address.toLowerCase())).size === rows.length);
  return rows;
}

function displayTime(value: unknown) {
  requireState(object(value) && value.timeZone === "UTC" && typeof value.dateTime === "string" &&
    z.iso.datetime().safeParse(value.dateTime + "Z").success);
  return value.dateTime + "Z";
}

type EventOptions = { response: boolean; appointment: boolean; update: boolean; cancel: boolean };
type Snapshot = Record<string, unknown>;

// A master can send one notice per edited exception with different attendees.
// Restrict existing-item actions to a single event or an exact occurrence.
export function inspectEvent(row: Snapshot, key: string, owner: string, header: string | null, opts: EventOptions) {
  const { response, appointment, update, cancel } = opts;
  const tag = row["@odata.etag"] ?? header;
  requireState(typeof tag === "string" && /^(W\/)?"[!#-~]{1,512}"$/.test(tag) && (header === null || header === tag));
  requireState(row.id === key && typeof row.changeKey === "string" && row.changeKey.length && row.changeKey.length <= 512 &&
    row.isCancelled === false && row.isDraft === false && row.hideAttendees === false && row.isAllDay === false &&
    row.recurrence === null && subject.safeParse(row.subject).success && object(row.organizer) && object(row.organizer.emailAddress));
  const related = row.type === "occurrence" || row.type === "exception";
  if (related) {
    requireState(typeof row.seriesMasterId === "string" && id.test(row.seriesMasterId) && row.seriesMasterId !== key &&
      typeof row.originalStart === "string" && z.iso.datetime().safeParse(row.originalStart).success);
  } else requireState(row.type === "singleInstance" && row.seriesMasterId == null && row.originalStart == null);
  const organizer = smtp.safeParse(row.organizer.emailAddress.address);
  requireState(organizer.success && row.isOrganizer === !response &&
    (owner.toLowerCase() === organizer.data.toLowerCase()) === !response);
  requireState(!Object.hasOwn(row, "attendees@odata.nextLink") &&
    (!Object.hasOwn(row, "attendees@odata.count") || Array.isArray(row.attendees) && row["attendees@odata.count"] === row.attendees.length));
  const people = roster(row.attendees);
  requireState((people.length === 0) === appointment && !people.some(p => p.address.toLowerCase() === organizer.data.toLowerCase()));
  const own = people.find(p => p.address.toLowerCase() === owner.toLowerCase());
  requireState(object(row.responseStatus));
  if (response) {
    requireState(own && own.type !== "resource" && typeof row.responseStatus.response === "string" &&
      ["notResponded", "tentativelyAccepted", "accepted", "declined"].includes(row.responseStatus.response));
  } else requireState(row.responseStatus.response === "organizer");

  const start = displayTime(row.start), end = displayTime(row.end);
  requireState(Date.parse(start) < Date.parse(end));
  requireState(object(row.location) && (row.location.displayName === "" || subject.safeParse(row.location.displayName).success));
  const addresses = response ? [organizer.data] : people.map(person => person.address);
  const fields = [
    { label: "Event ID", value: key },
    { label: "Subject", value: String(row.subject) },
    { label: "Scope", value: related ? "Only this " + row.type + " in series " + row.seriesMasterId : "Single event" },
    ...(related ? [{ label: "Original start", value: String(row.originalStart) }] : []),
    { label: "Current time in UTC", value: start + " – " + end },
    { label: "Location", value: String(row.location.displayName || "None") },
    { label: "Organizer", value: organizer.data },
    { label: "Your role", value: response ? "Attendee" : "Organizer" },
    { label: "Current response", value: String(row.responseStatus.response) },
    ...people.map(p => ({ label: "Current attendee (" + p.type + ")", value: p.address })),
    { label: "After approval", value: update ? "Same attendees at the new time." :
      response ? "Your response changes. The attendee list is unchanged." :
      cancel ? "Cancel this meeting and move it to Deleted Items." : "Remove this appointment." },
    { label: "Notices", value: appointment ? "None" : response ? "Send your response to the organizer." :
      (cancel ? "Send cancellation" : "Send the time update") + " to every attendee. Lists may reach additional people." },
    ...addresses.map(address => ({ label: "Notify", value: address })),
    { label: "Version check", value: "Outlook may change after the final check. The service may ignore a conditional request." },
  ];
  return { tag, fields, version: row.changeKey, type: row.type, people, start, end };
}
