import { createHash } from "node:crypto";
import { z } from "zod";
import { smtp, smtpList } from "./calendar-guard.ts";
import { eventFields, inspectEvent, requireState, roster, subject } from "./calendar-event.ts";
import type { EffectOutcome, EffectPlan, EffectReview } from "./effects.ts";
import { GraphError, id, object } from "./mail.ts";
import { referenceExample, referencePattern, type Consumes } from "./references.ts";
import { backoff, graphObject, type GraphGrant, type MailReader } from "./transport.ts";

const copy = {
  appointment: ["Create an appointment", "Crear una cita", "個人の予定を作成",
    "Add an appointment to your default calendar without sending invitations."],
  invite: ["Send meeting invitations", "Enviar invitaciones a una reunión", "会議の招待を送信",
    "Create a meeting in your default calendar and send invitations to every listed address."],
  rescheduleAppointment: ["Reschedule an appointment", "Cambiar la hora de una cita", "個人の予定の日時を変更",
    "Move one appointment or occurrence without sending invitations."],
  rescheduleMeeting: ["Reschedule a meeting and notify attendees", "Reprogramar y notificar a los asistentes", "会議を変更して参加者に通知",
    "Move one meeting or occurrence that you organize and send an update to every attendee."],
  deleteAppointment: ["Delete an appointment", "Eliminar una cita", "個人の予定を削除",
    "Remove one appointment or occurrence without notifying anyone."],
  cancel: ["Cancel a meeting and notify attendees", "Cancelar la reunión y avisar a los asistentes", "会議をキャンセルして参加者に通知",
    "Cancel one meeting or occurrence that you organize, notify every attendee and move it to Deleted Items."],
  accept: ["Accept and notify the organizer", "Aceptar y avisar al organizador", "承諾して主催者に通知",
    "Accept one invitation or occurrence and send your response to the organizer."],
  tentativelyAccept: ["Tentatively accept and notify the organizer", "Aceptar provisionalmente y avisar al organizador", "仮承諾して主催者に通知",
    "Tentatively accept one invitation or occurrence and send your response to the organizer."],
  decline: ["Decline and notify the organizer", "Rechazar y avisar al organizador", "辞退して主催者に通知",
    "Decline one invitation or occurrence and send your response to the organizer. It may disappear from your calendar."],
} as const;
type Action = keyof typeof copy;
export type CalendarChangeSpec = { calendarAction: Action; named?: true };
const calendarFields = ["id", "name", "owner", "canEdit", "canShare", "isDefaultCalendar", "isSharedWithMe", "changeKey"];
const origin = "https://graph.microsoft.com/v1.0";
const ref = z.string().regex(referencePattern);
const utc = z.iso.datetime({ precision: 0 });
const dates = { startDateTime: utc, endDateTime: utc };
const exampleDates = { startDateTime: "2030-02-04T09:00:00Z", endDateTime: "2030-02-04T10:00:00Z" };
const weekdays = ["sunday", "monday", "tuesday", "wednesday", "thursday", "friday", "saturday"];
const version = "v1.0" as const;
const scope = "Calendars.ReadWrite";

function digest(value: unknown) {
  return createHash("sha256").update(JSON.stringify(value)).digest("base64url");
}

function time(value: string) {
  return { dateTime: value.slice(0, -1), timeZone: "UTC" };
}

function interval(args: Record<string, unknown>) {
  const start = String(args.startDateTime), end = String(args.endDateTime);
  if (end <= start || start.slice(0, 10) !== end.slice(0, 10)) throw new GraphError("invalid_arguments");
  return { start: time(start), end: time(end) };
}

function proposal(args: Record<string, unknown>) {
  const start = String(args.startDateTime);
  const weekly = args.weeklyCount;
  const attendees = Array.isArray(args.attendees) ? args.attendees.map(address => ({ emailAddress: { address }, type: "required" })) : [];
  return {
    subject: args.subject, ...interval(args), attendees,
    ...(typeof weekly === "number" && { recurrence: {
      pattern: { type: "weekly", interval: 1, daysOfWeek: [weekdays[new Date(start).getUTCDay()]], firstDayOfWeek: "sunday" },
      range: { type: "numbered", startDate: start.slice(0, 10), numberOfOccurrences: weekly, recurrenceTimeZone: "UTC" },
    } }),
  };
}

function wire(url: URL, method: string, controller: AbortController, bearer: string, body?: string, tag?: string) {
  return new Request(url, { method, body, redirect: "manual",
    signal: AbortSignal.any([controller.signal, AbortSignal.timeout(12_000)]),
    headers: { Authorization: "Bearer " + bearer, Accept: "application/json",
      ...(tag && { "If-Match": tag }), ...(body && { "Content-Type": "application/json" }) } });
}

async function send(request: Request, throttle: (wait: number) => void) {
  const response = await fetch(request);
  if (response.status === 429 || response.status === 503) throttle(backoff(response.headers.get("Retry-After"), 0));
  return response;
}

function sameTime(raw: unknown, expected: { dateTime: string }) {
  return object(raw) && raw.timeZone === "UTC" && typeof raw.dateTime === "string" &&
    raw.dateTime.replace(/\.0{1,7}$/, "") === expected.dateTime;
}

type CurrentEvent = ReturnType<typeof inspectEvent> & { eventId: string };

async function outcome(response: Response, status: number, payload?: ReturnType<typeof proposal>,
  event?: CurrentEvent, moved?: ReturnType<typeof interval>): Promise<EffectOutcome> {
  if (response.redirected || response.status !== status) {
    void response.body?.cancel().catch(() => {});
    if (!response.redirected && [404, 409, 410, 412].includes(response.status)) return { status: "Rejected", conflict: true };
    if (!response.redirected && [400, 401, 403, 405, 413, 415, 422, 429].includes(response.status)) return { status: "Rejected" };
    return { status: "Unknown" };
  }
  if (status === 202 || status === 204) {
    requireState(!response.body);
    return { status: status === 202 ? "Accepted" : "Completed" };
  }
  const row = await graphObject(response, status);
  if (event && moved) {
    requireState(!Object.hasOwn(row, "@odata.nextLink") && row.id === event.eventId && row.isOrganizer === true &&
      row.isCancelled === false && (row.type === event.type || event.type === "occurrence" && row.type === "exception") &&
      sameTime(row.start, moved.start) && sameTime(row.end, moved.end) && digest(roster(row.attendees)) === digest(event.people));
    return { status: "Completed" };
  }
  requireState(payload);
  requireState(!Object.hasOwn(row, "@odata.nextLink") && typeof row.id === "string" && id.test(row.id) &&
    row.subject === payload.subject && row.isOrganizer === true && row.isCancelled === false &&
    sameTime(row.start, payload.start) && sameTime(row.end, payload.end) &&
    digest(roster(row.attendees)) === digest(roster(payload.attendees)));
  if (payload.recurrence) {
    const series = row.recurrence;
    requireState(row.type === "seriesMaster" && object(series) && object(series.pattern) && object(series.range) &&
      series.pattern.type === "weekly" && series.pattern.interval === 1 &&
      digest(series.pattern.daysOfWeek) === digest(payload.recurrence.pattern.daysOfWeek) &&
      series.range.type === "numbered" && series.range.startDate === payload.recurrence.range.startDate &&
      series.range.numberOfOccurrences === payload.recurrence.range.numberOfOccurrences && series.range.recurrenceTimeZone === "UTC");
  } else requireState(row.type === "singleInstance" && row.recurrence === null);
  return { status: "Completed" };
}

export function defineCalendarChange(spec: CalendarChangeSpec) {
  const named = Object.hasOwn(spec, "named");
  requireState(Object.keys(spec).length === (named ? 2 : 1) && (!named || spec.named === true) &&
    Object.hasOwn(spec, "calendarAction") && Object.hasOwn(copy, spec.calendarAction));
  const action = spec.calendarAction;
  const op = (named ? "calendar.named." : "calendar.") + action;
  const calendar = named ? "/me/calendars/{calendar-id}" : "/me/calendar";
  const events = calendar + "/events";
  const entity = named ? "me.calendars" : "me.calendar";
  const [english, spanish, japanese, description] = copy[action];
  const en = named ? english + " (other calendar)" : english;
  const es = named ? spanish + " (otro calendario propio)" : spanish;
  const ja = named ? japanese + "（自分の他の予定表）" : japanese;
  const consequence = named ? description.replace("your default calendar", "another calendar you own") : description;
  const invite = action === "invite";
  const create = invite || action === "appointment";
  const update = action === "rescheduleAppointment" || action === "rescheduleMeeting";
  const remove = action === "deleteAppointment";
  const cancel = action === "cancel";
  const response = action === "accept" || action === "tentativelyAccept" || action === "decline";
  const appointment = remove || action === "appointment" || action === "rescheduleAppointment";
  const effect = appointment ? "write" as const : "send" as const;
  const fields = create ? ["subject", "startDateTime", "endDateTime", "weeklyCount", ...(invite ? ["attendees"] : [])]
    : update ? ["startDateTime", "endDateTime"] : [];
  const calendarRule = named ? { kind: "calendar.owned", from: ["calendar.personal.calendars"] }
    : { kind: "calendar.default", from: ["calendar.personal.default"] };
  const eventRule = named
    ? { kind: "calendar.namedEvent", from: ["calendar.personal.namedEvents", "calendar.personal.namedView"], parents: ["calendarId"] }
    : { kind: "calendar.defaultEvent", from: ["calendar.personal.events", "calendar.personal.view"] };
  const instanceRule = named
    ? { kind: "calendar.namedInstance", from: ["calendar.personal.namedInstances"], parents: ["calendarId", "eventId"] }
    : { kind: "calendar.defaultInstance", from: ["calendar.personal.instances"], parents: ["eventId"] };
  const shape: Record<string, z.ZodType> = { calendarId: ref.describe("Reference from " + calendarRule.from.join(" or ")) };
  if (create) Object.assign(shape, { subject, ...dates,
    weeklyCount: z.int().min(2).max(12).optional().describe("Total weekly occurrences, including the first") });
  else {
    shape.eventId = ref.describe("Reference from " + eventRule.from.join(" or ") + ". For a series, also supply occurrenceId.");
    shape.occurrenceId = ref.optional().describe("One occurrence from " + instanceRule.from[0] + " for the series in eventId.");
  }
  if (update) Object.assign(shape, dates);
  if (invite) shape.attendees = smtpList;
  const schema = z.strictObject(shape);
  const args = z.toJSONSchema(schema);
  const example = { calendarId: referenceExample, ...(create ? { subject: "Planning" } : { eventId: referenceExample }),
    ...((create || update) && exampleDates), ...(invite && { attendees: ["person@example.org"] }) };
  const consumes: Consumes = { calendarId: calendarRule, ...(!create && { eventId: eventRule }) };
  // Optional lookups are checked alongside their parent at use time. Requiring
  // this issuer for an unrelated single event would expand the requested grant.
  const occurrence = { occurrenceId: instanceRule };
  const requiresRights = Object.freeze<string[]>([]);
  const operationId = create ? entity + ".CreateEvents" : update ? entity + ".UpdateEvents" :
    remove ? entity + ".DeleteEvents" : (named ? "me.calendars.calendar.events.event." : "me.calendar.events.event.") + action;
  const status = create ? 201 : update ? 200 : remove ? 204 : 202;
  const item = events + "/{event-id}";
  const path = create ? events : update || remove ? item : item + "/" + action;
  const method = update ? "PATCH" as const : remove ? "DELETE" as const : "POST" as const;
  const documentation = create ? "user-post-events" : "event-" + (update ? "update" : remove ? "delete" : action.toLowerCase());
  const preflights = Object.freeze([Object.freeze({
    id: op + ".preflight", authority: op, target: "me", version, path: calendar, method: "GET", operationId: named ? "me.GetCalendars" : "me.GetCalendar",
    documentation: "calendar-get", scope: "Calendars.ReadBasic", paging: "single", effect: "read" as const,
    role: "preflight" as const, consumer: operationId, projection: JSON.stringify(calendarFields),
    preconditions: JSON.stringify({ match: "calendarId", owner: true, isDefaultCalendar: !named, canEdit: true }),
  }), ...(create ? [] : [Object.freeze({
    id: op + ".preflight2", authority: op, target: "me", version, path: item, method: "GET", operationId: entity + ".GetEvents",
    documentation: "event-get", scope: "Calendars.Read", paging: "single", effect: "read" as const,
    role: "preflight" as const, consumer: operationId, projection: JSON.stringify(eventFields),
    preconditions: JSON.stringify({ match: "eventId", etag: true, recipientLimit: 5, seriesMaster: false, occurrenceMatch: "seriesMasterId" }),
  })])]);
  const transport = Object.freeze({
    id: op, authority: op, target: "me", version, path, method, operationId,
    documentation, scope, paging: "single", effect, role: "change" as const,
    projection: JSON.stringify(create ? ["id", "subject", "start", "end", "attendees", "recurrence", "type", "isOrganizer", "isCancelled"]
      : update ? ["id", "start", "end", "attendees", "type", "isOrganizer", "isCancelled"] : []),
    preconditions: JSON.stringify({ guard: "calendar", calendarAction: action, ...(named && { named }), args, consumes, fields, status,
      role: create ? "owner" : response ? "attendee" : "organizer", timeZone: "UTC", requiresRights, preflights,
      ...(create ? { pattern: "weekly", attendeeType: invite ? "required" : null }
        : { ifMatch: true, seriesMatch: true, occurrence, ...(response && { sendResponse: true }) }) }),
  });
  const guidance = Object.freeze({ consequence,
    changed: "Check the calendar and event again before requesting fresh approval.",
    reconcile: (create ? "Look for the event and any invitations in Outlook." :
      response ? "Check your response and sent mail in Outlook." : cancel || remove ? "Check the calendar, Deleted Items and any cancellation notices in Outlook." :
      "Check the event time and any updates in Outlook.") + " Do not repeat the action while its outcome is uncertain.",
  });
  const limits = digest([1, transport, guidance, en]);
  const right = Object.freeze({ id: op, revision: create ? "1" : "2", effect, label: en, description: consequence, scopes: Object.freeze([scope]), limits });
  const params = "calendarId:string," + (create ? "subject:string,startDateTime:string,endDateTime:string" +
    (invite ? ",attendees:string[]" : "") + ",weeklyCount?:number" :
    "eventId:string" + (update ? ",startDateTime:string,endDateTime:string" : "") + ",occurrenceId?:string");
  const result = "{intentId:string,status:string,approvalUrl?:string,guidance?:string}";
  const operation = Object.freeze({ op, right: op, effect, topic: "calendar.personal", source: "Calendar",
    label: Object.freeze({ en, es, ja }), terms: [en, es, ja].join(" "), example, args, result, signature: op + "(" + params + ") -> " + result });

  function plan(grant: GraphGrant, input: unknown, reader: MailReader): EffectPlan {
    function authorize() {
      grant.recheck();
      requireState(grant.rights.some(actual => actual.id === op && actual.revision === right.revision &&
        actual.effect === effect && actual.limits === limits && actual.scopes.length === 1 && actual.scopes[0] === scope));
    }
    authorize();
    const parsed = schema.safeParse(input);
    if (!parsed.success) throw new GraphError("invalid_arguments");
    const data = parsed.data;
    const instance = Object.hasOwn(data, "occurrenceId");
    const refs = { calendarId: data.calendarId, ...(!create && { eventId: data.eventId }),
      ...(instance && { occurrenceId: data.occurrenceId }) };
    const created = create ? proposal(data) : undefined;
    const moved = update ? interval(data) : undefined;
    const payload = created ?? moved ?? (response ? { sendResponse: true } : cancel ? {} : null);
    const json = remove ? undefined : JSON.stringify(payload);
    let prepared = false;
    let current: { approved: string; url: URL; event?: CurrentEvent; recheck(): void } | undefined;
    async function review(): Promise<EffectReview> {
      authorize();
      requireState(!prepared);
      current = undefined;
      const proof = await reader.resolveChange(grant, instance ? { ...consumes, ...occurrence } : consumes, refs);
      function recheck() {
        authorize();
        proof.recheck();
      }
      recheck();
      async function inspect(url: URL, select: string[]) {
        url.searchParams.set("$select", select.join(","));
        const result = await grant.dispatch(op, bearer => {
          recheck();
          const controller = new AbortController();
          const request = wire(url, "GET", controller, bearer);
          return reader.prepareMail(grant, controller, async throttle => {
            recheck();
            const reply = await send(request, throttle);
            return { data: await graphObject(reply, 200), tag: reply.headers.get("etag") };
          });
        });
        recheck();
        requireState(!Object.hasOwn(result.data, "@odata.nextLink"));
        return result;
      }
      const calendarId = proof.args.calendarId;
      requireState(typeof calendarId === "string" && id.test(calendarId));
      const target = origin + calendar.replace("{calendar-id}", encodeURIComponent(calendarId));
      const { data: row } = await inspect(new URL(target), calendarFields);
      requireState(row.id === proof.args.calendarId && subject.safeParse(row.name).success &&
        row.canEdit === true && row.canShare === true && row.isDefaultCalendar === !named && row.isSharedWithMe === false &&
        object(row.owner) && typeof row.changeKey === "string" && row.changeKey.length && row.changeKey.length <= 512);
      const owner = smtp.safeParse(row.owner.address);
      requireState(owner.success);
      let event: CurrentEvent | undefined;
      let url = new URL(target + "/events");
      if (created) {
        requireState(!roster(created.attendees).some(person => person.address.toLowerCase() === owner.data.toLowerCase()));
      } else {
        const eventId = instance ? proof.args.occurrenceId : proof.args.eventId;
        requireState(typeof eventId === "string" && id.test(eventId));
        const encoded = encodeURIComponent(eventId);
        const inspected = await inspect(new URL(target + "/events/" + encoded), eventFields);
        if (instance) requireState(inspected.data.seriesMasterId === proof.args.eventId &&
          (inspected.data.type === "occurrence" || inspected.data.type === "exception"));
        event = { eventId, ...inspectEvent(inspected.data, eventId, owner.data, inspected.tag, { response, appointment, update, cancel }) };
        if (moved) requireState(Date.parse(event.start) !== Date.parse(String(data.startDateTime)) ||
          Date.parse(event.end) !== Date.parse(String(data.endDateTime)));
        url = new URL(target + "/events/" + encoded + (remove || update ? "" : "/" + action));
      }
      const review: EffectReview = {
        title: en, target: digest(["calendar", row.id]), expiresAt: proof.expiresAt,
        fields: [
          { label: named ? "Other calendar" : "Default calendar", value: String(row.name) },
          { label: "Calendar ID", value: String(row.id) },
          { label: "Owner", value: owner.data },
          { label: "Action", value: consequence },
          ...(event?.fields ?? []),
          ...(moved ? [{ label: "New time in UTC", value: data.startDateTime + " – " + data.endDateTime }] : []),
          ...(created ? [
            { label: "Subject", value: String(created.subject) },
            { label: "Time in UTC", value: data.startDateTime + " – " + data.endDateTime },
            { label: "Repeat", value: data.weeklyCount ? "Weekly in UTC, " + data.weeklyCount + " occurrences including the first" : "Once" },
            ...(created.recurrence ? [{ label: "All dates in UTC", value: Array.from({ length: created.recurrence.range.numberOfOccurrences },
              (_, i) => new Date(Date.parse(String(data.startDateTime)) + i * 604_800_000).toISOString().slice(0, 10)).join(", ") }] : []),
            { label: "Invitations", value: invite ? "Send to all required attendees. Distribution lists can reach additional people." : "None" },
            ...created.attendees.map(person => ({ label: "Required attendee", value: person.emailAddress.address })),
          ] : []),
        ],
        preconditions: { ids: proof.args, calendarVersion: row.changeKey, operationId, payload, ...(event && { eventVersion: event.version, tag: event.tag }) },
      };
      current = { approved: JSON.stringify(review), recheck, url, event };
      return structuredClone(review);
    }
    function prepare(approved: EffectReview, bearer: string) {
      const state = current;
      current = undefined;
      requireState(!prepared && state && JSON.stringify(approved) === state.approved);
      prepared = true;
      state.recheck();
      const controller = new AbortController();
      const request = wire(state.url, method, controller, bearer, json, state.event?.tag);
      return reader.prepareMail(grant, controller, async (throttle): Promise<EffectOutcome> => {
        state.recheck();
        try { return await outcome(await send(request, throttle), status, created, state.event, moved); }
        catch { return { status: "Unknown" }; }
      });
    }
    return { right: op, args: structuredClone(data), lock: digest(["calendar", refs]), transportRevision: limits, review, prepare };
  }
  return Object.freeze({ right, operation, transport, guidance, preflights, requiresRights, plan, requiresProof: true });
}
