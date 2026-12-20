import { createHash } from "node:crypto";
import { z } from "zod";
import { smtp, smtpList } from "./calendar-guard.ts";
import type { EffectOutcome, EffectPlan, EffectReview } from "./effects.ts";
import { GraphError, id, object } from "./mail.ts";
import { referenceExample, referencePattern, type Consumes } from "./references.ts";
import { backoff, graphObject, type GraphGrant, type MailReader } from "./transport.ts";

const copy = {
  appointment: ["Create an appointment", "Crear una cita", "個人の予定を作成",
    "Add an appointment to your default calendar without sending invitations."],
  invite: ["Send meeting invitations", "Enviar invitaciones a una reunión", "会議の招待を送信",
    "Create a meeting in your default calendar and send invitations to every listed address."],
} as const;
type Action = keyof typeof copy;
export type CalendarChangeSpec = { calendarAction: Action };
const calendar = "/me/calendar";
const events = calendar + "/events";
const calendarFields = ["id", "name", "owner", "canEdit", "canShare", "isDefaultCalendar", "isSharedWithMe", "changeKey"];
const origin = "https://graph.microsoft.com/v1.0";
const ref = z.string().regex(referencePattern);
const subject = z.string().min(1).max(200).regex(/^[^\p{Cc}\p{Cf}\p{Cs}\p{Zl}\p{Zp}]+$/u)
  .refine(value => !!value.trim() && value === value.trim() && !/\p{Default_Ignorable_Code_Point}/u.test(value));
const utc = z.iso.datetime({ precision: 0 });
const dates = { startDateTime: utc, endDateTime: utc };
const exampleDates = { startDateTime: "2030-02-04T09:00:00Z", endDateTime: "2030-02-04T10:00:00Z" };
const weekdays = ["sunday", "monday", "tuesday", "wednesday", "thursday", "friday", "saturday"];
const version = "v1.0" as const;
const scope = "Calendars.ReadWrite";

function requireState(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("unavailable");
}

function digest(value: unknown) {
  return createHash("sha256").update(JSON.stringify(value)).digest("base64url");
}

function time(value: string) {
  return { dateTime: value.slice(0, -1), timeZone: "UTC" };
}

function proposal(args: Record<string, unknown>) {
  const start = String(args.startDateTime), end = String(args.endDateTime);
  if (end <= start || start.slice(0, 10) !== end.slice(0, 10)) throw new GraphError("invalid_arguments");
  const weekly = args.weeklyCount;
  const attendees = Array.isArray(args.attendees) ? args.attendees.map(address => ({ emailAddress: { address }, type: "required" })) : [];
  return {
    subject: args.subject, start: time(start), end: time(end), attendees,
    ...(typeof weekly === "number" && { recurrence: {
      pattern: { type: "weekly", interval: 1, daysOfWeek: [weekdays[new Date(start).getUTCDay()]], firstDayOfWeek: "sunday" },
      range: { type: "numbered", startDate: start.slice(0, 10), numberOfOccurrences: weekly, recurrenceTimeZone: "UTC" },
    } }),
  };
}

function wire(url: URL, method: string, controller: AbortController, bearer: string, body?: string) {
  return new Request(url, { method, body, redirect: "manual",
    signal: AbortSignal.any([controller.signal, AbortSignal.timeout(12_000)]),
    headers: { Authorization: "Bearer " + bearer, Accept: "application/json",
      ...(body && { "Content-Type": "application/json" }) } });
}

async function send(request: Request, throttle: (wait: number) => void) {
  const response = await fetch(request);
  if (response.status === 429 || response.status === 503) throttle(backoff(response.headers.get("Retry-After"), 0));
  return response;
}

function recipients(value: unknown) {
  requireState(Array.isArray(value) && value.length <= 5);
  const rows = value.map(person => {
    requireState(object(person) && object(person.emailAddress) && person.type === "required");
    const address = smtp.safeParse(person.emailAddress.address);
    requireState(address.success);
    return address.data.toLowerCase();
  }).sort();
  requireState(new Set(rows).size === rows.length);
  return rows;
}

function sameTime(raw: unknown, expected: { dateTime: string }) {
  return object(raw) && raw.timeZone === "UTC" && typeof raw.dateTime === "string" &&
    raw.dateTime.replace(/\.0{1,7}$/, "") === expected.dateTime;
}

async function outcome(response: Response, status: number, payload: ReturnType<typeof proposal>): Promise<EffectOutcome> {
  if (response.redirected || response.status !== status) {
    void response.body?.cancel().catch(() => {});
    if (!response.redirected && [404, 409, 410, 412].includes(response.status)) return { status: "Rejected", conflict: true };
    if (!response.redirected && [400, 401, 403, 405, 413, 415, 422, 429].includes(response.status)) return { status: "Rejected" };
    return { status: "Unknown" };
  }
  const row = await graphObject(response, status);
  requireState(!Object.hasOwn(row, "@odata.nextLink") && typeof row.id === "string" && id.test(row.id) &&
    row.subject === payload.subject && row.isOrganizer === true && row.isCancelled === false &&
    sameTime(row.start, payload.start) && sameTime(row.end, payload.end) &&
    digest(recipients(row.attendees)) === digest(recipients(payload.attendees)));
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
  requireState(Object.keys(spec).length === 1 && Object.hasOwn(spec, "calendarAction") && Object.hasOwn(copy, spec.calendarAction));
  const action = spec.calendarAction;
  const op = "calendar." + action;
  const [en, es, ja, consequence] = copy[action];
  const invite = action === "invite";
  const effect = invite ? "send" as const : "write" as const;
  const fields = ["subject", "startDateTime", "endDateTime", "weeklyCount", ...(invite ? ["attendees"] : [])];
  const shape: Record<string, z.ZodType> = { calendarId: ref.describe("Reference from calendar.personal.default"),
    subject, ...dates, weeklyCount: z.int().min(2).max(12).optional().describe("Total weekly occurrences, including the first") };
  if (invite) shape.attendees = smtpList;
  const schema = z.strictObject(shape);
  const args = z.toJSONSchema(schema);
  const example = { calendarId: referenceExample, subject: "Planning", ...exampleDates, ...(invite && { attendees: ["person@example.org"] }) };
  const consumes: Consumes = { calendarId: { kind: "calendar.default", from: ["calendar.personal.default"] } };
  const requiresRights = Object.freeze<string[]>([]);
  const operationId = "me.calendar.CreateEvents";
  const status = 201;
  const preflights = Object.freeze([Object.freeze({
    id: op + ".preflight", authority: op, target: "me", version, path: calendar, method: "GET", operationId: "me.GetCalendar",
    documentation: "calendar-get", scope: "Calendars.ReadBasic", paging: "single", effect: "read" as const,
    role: "preflight" as const, consumer: operationId, projection: JSON.stringify(calendarFields),
    preconditions: JSON.stringify({ match: "calendarId", owner: true, isDefaultCalendar: true, canEdit: true }),
  })]);
  const transport = Object.freeze({
    id: op, authority: op, target: "me", version, path: events, method: "POST" as const, operationId,
    documentation: "user-post-events", scope, paging: "single", effect, role: "change" as const,
    projection: JSON.stringify(["id", "subject", "start", "end", "attendees", "recurrence", "type", "isOrganizer", "isCancelled"]),
    preconditions: JSON.stringify({ guard: "calendar", calendarAction: action, args, consumes, fields, status, role: "owner",
      timeZone: "UTC", pattern: "weekly", attendeeType: invite ? "required" : null, requiresRights, preflights }),
  });
  const guidance = Object.freeze({ consequence,
    changed: "Check the calendar and event again before requesting fresh approval.",
    reconcile: "Look for the event and any invitations in Outlook. Do not repeat the action while its outcome is uncertain.",
  });
  const limits = digest([1, transport, guidance, en]);
  const right = Object.freeze({ id: op, revision: "1", effect, label: en, description: consequence, scopes: Object.freeze([scope]), limits });
  const params = "calendarId:string,subject:string,startDateTime:string,endDateTime:string" +
    (invite ? ",attendees:string[]" : "") + ",weeklyCount?:number";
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
    const refs = { calendarId: data.calendarId };
    const payload = proposal(data);
    const json = JSON.stringify(payload);
    let prepared = false;
    let current: { approved: string; recheck(): void } | undefined;
    async function review(): Promise<EffectReview> {
      authorize();
      requireState(!prepared);
      current = undefined;
      const proof = await reader.resolveChange(grant, consumes, refs);
      function recheck() {
        authorize();
        proof.recheck();
      }
      recheck();
      const url = new URL(origin + calendar);
      url.searchParams.set("$select", calendarFields.join(","));
      const row = await grant.dispatch(op, bearer => {
        recheck();
        const controller = new AbortController();
        const request = wire(url, "GET", controller, bearer);
        return reader.prepareMail(grant, controller, async throttle => {
          recheck();
          return graphObject(await send(request, throttle), 200);
        });
      });
      recheck();
      requireState(!Object.hasOwn(row, "@odata.nextLink") && row.id === proof.args.calendarId && subject.safeParse(row.name).success &&
        row.canEdit === true && row.canShare === true && row.isDefaultCalendar === true && row.isSharedWithMe === false &&
        object(row.owner) && typeof row.changeKey === "string" && row.changeKey.length && row.changeKey.length <= 512);
      const owner = smtp.safeParse(row.owner.address);
      requireState(owner.success && !recipients(payload.attendees).includes(owner.data.toLowerCase()));
      const review: EffectReview = {
        title: en, target: digest(["calendar", row.id]), expiresAt: proof.expiresAt,
        fields: [
          { label: "Default calendar", value: String(row.name) },
          { label: "Owner", value: owner.data },
          { label: "Subject", value: String(payload.subject) },
          { label: "Time in UTC", value: data.startDateTime + " – " + data.endDateTime },
          { label: "Repeat", value: data.weeklyCount ? "Weekly in UTC, " + data.weeklyCount + " occurrences including the first" : "Once" },
          ...(payload.recurrence ? [{ label: "All dates in UTC", value: Array.from({ length: payload.recurrence.range.numberOfOccurrences },
            (_, i) => new Date(Date.parse(String(data.startDateTime)) + i * 604_800_000).toISOString().slice(0, 10)).join(", ") }] : []),
          { label: "Invitations", value: invite ? "Send to all required attendees. Distribution lists can reach additional people." : "None" },
          ...payload.attendees.map(person => ({ label: "Required attendee", value: person.emailAddress.address })),
        ],
        preconditions: { ids: proof.args, calendarVersion: row.changeKey, operationId, payload },
      };
      current = { approved: JSON.stringify(review), recheck };
      return structuredClone(review);
    }
    function prepare(approved: EffectReview, bearer: string) {
      const state = current;
      current = undefined;
      requireState(!prepared && state && JSON.stringify(approved) === state.approved);
      prepared = true;
      state.recheck();
      const controller = new AbortController();
      const request = wire(new URL(origin + events), "POST", controller, bearer, json);
      return reader.prepareMail(grant, controller, async (throttle): Promise<EffectOutcome> => {
        state.recheck();
        try { return await outcome(await send(request, throttle), status, payload); }
        catch { return { status: "Unknown" }; }
      });
    }
    return { right: op, args: structuredClone(data), lock: digest(["calendar", refs]), transportRevision: limits, review, prepare };
  }
  return Object.freeze({ right, operation, transport, guidance, preflights, requiresRights, plan, requiresProof: true });
}
