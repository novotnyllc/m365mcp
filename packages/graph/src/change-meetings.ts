import { effectReceipt, receiptRevision } from "./effect-receipt.ts";
import { createHash } from "node:crypto";
import { z } from "zod";
import type { EffectOutcome, EffectPlan, EffectReview } from "./effects.ts";
import { GraphError, id, object } from "./mail.ts";
import { referenceExample, referencePattern, type Consumes } from "./references.ts";
import { backoff, graphObject, type GraphGrant, type MailReader } from "./transport.ts";

// Standalone online meetings only. Creating one never adds a calendar event, attendees or
// invitations. Meeting options apply only to a meeting you organize and never notify anyone.
// Schedule edits and deletion stay out: nothing in the pinned resource distinguishes a
// standalone meeting from one backing a calendar event, so they could desynchronize it.
const copy = {
  create: ["Create a standalone online meeting", "Crear una reunión en línea independiente", "独立したオンライン会議を作成",
    "Create a Teams online meeting with a subject and UTC time. It is not added to any calendar, no one is invited and transcripts are not available for it later."],
  createOrGet: ["Create or reuse a standalone meeting by external ID", "Crear o reutilizar una reunión independiente por ID externo", "外部 ID で独立した会議を作成または再利用",
    "Create a standalone Teams online meeting for an external ID you choose, or return your existing one with that ID unchanged. It is not added to any calendar and no one is invited."],
  options: ["Change online meeting options", "Cambiar las opciones de la reunión en línea", "オンライン会議のオプションを変更",
    "Change recording, transcription or presenter options of an online meeting you organize. Who can present, recording and transcription also change for a meeting already in progress; automatic recording does not. The documentation does not say whether participants are notified."],
} as const;
type Action = keyof typeof copy;
export type MeetingChangeSpec = { meetingAction: Action };
const version = "v1.0" as const;
const scope = "OnlineMeetings.ReadWrite";
const origin = "https://graph.microsoft.com/" + version;
const externalId = z.string().regex(/^[A-Za-z0-9._-]{1,128}$/);
const subject = z.string().min(1).max(255).regex(/^[^\p{Cc}\p{Cs}]+$/u).refine(value => value.trim() === value);
const utc = z.iso.datetime({ precision: 0 }).refine(value => value.endsWith("Z"));
const presenters = z.enum(["everyone", "organization", "organizer"]);
const options = { allowRecording: z.boolean(), allowTranscription: z.boolean(), recordAutomatically: z.boolean(),
  allowedPresenters: presenters } as const;
type Option = keyof typeof options;
const optionKeys = Object.keys(options) as Option[];
// The pinned update table lists which properties take effect for an in-progress meeting.
export const inProgress: Readonly<Record<Option, boolean>> = Object.freeze({
  allowRecording: true, allowTranscription: true, allowedPresenters: true, recordAutomatically: false,
});
const meetingRule = { kind: "meetings.online", from: ["meetings.online.find"] };
// A verified creation may return one short-lived sealed reference usable only by meetings.online.get.
export const sealedResult = Object.freeze({ kind: "meetings.online", consumer: "meetings.online.get", lifetime: 600_000 });
const current = ["id", "subject", "startDateTime", "endDateTime", "participants", ...optionKeys];

function requireState(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("unavailable");
}

function digest(value: unknown) {
  return createHash("sha256").update(JSON.stringify(value)).digest("base64url");
}

function wire(url: URL, method: string, controller: AbortController, bearer: string, body?: string) {
  return new Request(url, { method, body, redirect: "manual",
    signal: AbortSignal.any([controller.signal, AbortSignal.timeout(12_000)]),
    headers: { Authorization: "Bearer " + bearer, Accept: "application/json", ...(body && { "Content-Type": "application/json" }) } });
}

async function send(request: Request, throttle: (wait: number) => void) {
  const response = await fetch(request);
  if (response.status === 429 || response.status === 503) throttle(backoff(response.headers.get("Retry-After"), 0));
  return response;
}

function organizer(row: Record<string, unknown>) {
  const people = row.participants;
  const lead = object(people) && object(people.organizer) ? people.organizer : undefined;
  const user = lead && object(lead.identity) && object(lead.identity.user) ? lead.identity.user : undefined;
  return { id: typeof user?.id === "string" ? user.id.toLowerCase() : undefined,
    // Only an explicit, present attendee list counts as evidence. A missing or malformed list is unknown.
    attendees: object(people) && Array.isArray(people.attendees) ? people.attendees.length : undefined };
}

function sameInstant(raw: unknown, expected: string) {
  return typeof raw === "string" && Date.parse(raw) === Date.parse(expected);
}

export function defineMeetingChange(spec: MeetingChangeSpec) {
  requireState(object(spec) && Object.keys(spec).length === 1 && Object.hasOwn(copy, spec.meetingAction));
  const action = spec.meetingAction;
  const create = action === "create";
  const reuse = action === "createOrGet";
  const fresh = create || reuse;
  const op = create ? "meetings.online.create" : reuse ? "meetings.online.createOrGet" : "meetings.online.options";
  const [en, es, ja, consequence] = copy[action];
  const path = create ? "/me/onlineMeetings" : reuse ? "/me/onlineMeetings/createOrGet" : "/me/onlineMeetings/{onlineMeeting-id}";
  const method = fresh ? "POST" as const : "PATCH" as const;
  const operationId = create ? "me.CreateOnlineMeetings" : reuse ? "me.onlineMeetings.createOrGet" : "me.UpdateOnlineMeetings";
  const documentation = create ? "application-post-onlinemeetings" : reuse ? "onlinemeeting-createorget" : "onlinemeeting-update";
  const status = fresh ? 201 : 200;
  const shape: Record<string, z.ZodType> = fresh
    ? { ...(reuse && { externalId }), subject, startDateTime: utc, endDateTime: utc }
    : { meetingId: z.string().regex(referencePattern).describe("Reference from " + meetingRule.from.join(" or ")),
      ...Object.fromEntries(optionKeys.map(key => [key, options[key].optional()])) };
  const schema = z.strictObject(shape);
  const args = { ...z.toJSONSchema(schema), ...(!fresh && { anyOf: optionKeys.map(key => ({ required: [key] })) }) };
  const example = fresh ? { ...(reuse && { externalId: "planning-2030-02-04" }), subject: "Planning", startDateTime: "2030-02-04T09:00:00Z", endDateTime: "2030-02-04T10:00:00Z" }
    : { meetingId: referenceExample, allowRecording: false };
  const consumes: Consumes = fresh ? {} : { meetingId: meetingRule };
  const ids = fresh ? {} : { "onlineMeeting-id": "meetingId" };
  const fields = fresh ? [...(reuse ? ["externalId"] : []), "subject", "startDateTime", "endDateTime"] : optionKeys;
  const requiresRights = Object.freeze<string[]>([]);
  const preflights = Object.freeze(fresh ? [] : [Object.freeze({
    id: op + ".preflight", authority: op, target: "me", version, path, method: "GET", operationId: "me.GetOnlineMeetings",
    documentation: "onlinemeeting-get", scope: "OnlineMeetings.Read", paging: "single", effect: "read" as const,
    role: "preflight" as const, consumer: operationId, projection: JSON.stringify(current),
    preconditions: JSON.stringify({ match: "meetingId", organizer: "signed-in user" }),
  })]);
  const transport = Object.freeze({
    id: op, authority: op, target: "me", version, path, method, operationId, documentation, scope, paging: "single",
    effect: "write" as const, role: "change" as const,
    projection: JSON.stringify(fresh ? ["id", ...(reuse ? ["externalId"] : []), "subject", "startDateTime", "endDateTime", "participants"] : ["id", ...optionKeys]),
    preconditions: JSON.stringify({ guard: "meeting", meetingAction: action, args, ids, consumes, fields, status, receiptRevision,
      role: fresh ? "owner" : "organizer", timeZone: "UTC", attendees: fresh ? "none" : "unchanged", calendar: "none",
      requiresRights, preflights, ...(create && { sealedResult }), ...(reuse && { existing: 200 }) }),
  });
  const guidance = Object.freeze({ consequence,
    changed: "Check the meeting again before requesting fresh approval.",
    reconcile: (fresh ? "Look for the new meeting in Teams before trying again." : "Check the meeting options in Teams.") +
      " Do not repeat the action while its outcome is uncertain.",
  });
  const limits = digest([1, transport, guidance, en]);
  const right = Object.freeze({ id: op, revision: fresh ? "1" : "2", effect: "write" as const, label: en, description: consequence,
    scopes: Object.freeze([scope]), limits });
  const params = fresh ? (reuse ? "externalId:string," : "") + "subject:string,startDateTime:string,endDateTime:string"
    : "meetingId:string," + optionKeys.map(key => key + "?:" + (key === "allowedPresenters" ? "string" : "boolean")).join(",");
  const result = create ? "{intentId:string,status:string,id?:string,approvalUrl?:string,guidance?:string}"
    : "{intentId:string,status:string,approvalUrl?:string,guidance?:string}";
  const operation = Object.freeze({ op, right: op, effect: "write" as const, topic: "meetings.online", source: "Online meetings",
    label: Object.freeze({ en, es, ja }), terms: [en, es, ja].join(" "), example, args, result,
    signature: op + "(" + params + ") -> " + result });

  function plan(grant: GraphGrant, input: unknown, reader: MailReader): EffectPlan {
    function authorize() {
      grant.recheck();
      requireState(grant.rights.some(actual => actual.id === op && actual.revision === right.revision &&
        actual.effect === "write" && actual.limits === limits && actual.scopes.length === 1 && actual.scopes[0] === scope));
    }
    authorize();
    const parsed = schema.safeParse(input);
    if (!parsed.success) throw new GraphError("invalid_arguments");
    const data = parsed.data;
    const changes = Object.fromEntries(optionKeys.filter(key => data[key] !== undefined).map(key => [key, data[key]]));
    if (fresh) {
      const start = Date.parse(String(data.startDateTime)), end = Date.parse(String(data.endDateTime));
      if (!(end > start && end - start <= 86_400_000)) throw new GraphError("invalid_arguments");
    } else if (!Object.keys(changes).length) throw new GraphError("invalid_arguments");
    const body = fresh ? { ...(reuse && { externalId: data.externalId }), subject: data.subject, startDateTime: data.startDateTime, endDateTime: data.endDateTime } : changes;
    const json = JSON.stringify(body);
    let prepared = false;
    let state: { approved: string; url: URL; meetingId?: string; recheck(): void } | undefined;

    async function review(): Promise<EffectReview> {
      authorize();
      requireState(!prepared);
      state = undefined;
      if (fresh) {
        const url = new URL(origin + path);
        const review: EffectReview = {
          title: en, target: digest(["meetings", grant.identity.tid, grant.identity.oid]),
          fields: [
            { label: "Action", value: consequence },
            ...(reuse ? [{ label: "External ID", value: String(data.externalId) },
              { label: "If it exists", value: "Your existing meeting with this external ID is returned unchanged" }] : []),
            { label: "Subject", value: String(data.subject) },
            { label: "Time in UTC", value: data.startDateTime + " – " + data.endDateTime },
            { label: "Other options", value: "Not set by this request" },
            { label: "Calendar", value: "Not added to any calendar" },
            { label: "Invitations", value: "None" },
          ],
          preconditions: { operationId, payload: body },
        };
        state = { approved: JSON.stringify(review), url, recheck: authorize };
        return structuredClone(review);
      }
      const proof = await reader.resolveChange(grant, consumes, { meetingId: data.meetingId });
      function recheck() {
        authorize();
        proof.recheck();
      }
      recheck();
      const meetingId = proof.args.meetingId;
      requireState(typeof meetingId === "string" && id.test(meetingId));
      const url = new URL(origin + "/me/onlineMeetings/" + encodeURIComponent(meetingId));
      const get = new URL(url);
      get.searchParams.set("$select", current.join(","));
      const row = await grant.dispatch(op, bearer => {
        recheck();
        const controller = new AbortController();
        const request = wire(get, "GET", controller, bearer);
        return reader.prepareMail(grant, controller, async throttle => {
          recheck();
          return graphObject(await send(request, throttle), 200);
        });
      });
      recheck();
      const lead = organizer(row);
      requireState(!Object.hasOwn(row, "@odata.nextLink") && row.id === meetingId && subject.safeParse(row.subject).success &&
        typeof row.startDateTime === "string" && typeof row.endDateTime === "string" &&
        lead.id !== undefined && lead.id === grant.identity.oid.toLowerCase());
      const before = Object.fromEntries(optionKeys.map(key => [key, row[key] ?? null]));
      requireState(Object.entries(changes).some(([key, value]) => before[key] !== value));
      const review: EffectReview = {
        title: en, target: digest(["meetings", meetingId]), expiresAt: proof.expiresAt,
        fields: [
          { label: "Meeting", value: String(row.subject) },
          { label: "Time in UTC", value: row.startDateTime + " – " + row.endDateTime },
          { label: "Organizer", value: "You" },
          { label: "Action", value: consequence },
          ...Object.entries(changes).flatMap(([key, value]) => [
            { label: key, value: JSON.stringify(before[key]) + " → " + JSON.stringify(value) },
            { label: key + " in progress", value: inProgress[key as Option] ? "Applies" : "Does not apply" },
          ]),
          { label: "Concurrency", value: "A simultaneous change after the final check may be lost. There is no atomic version check." },
        ],
        preconditions: { ids: proof.args, operationId, current: before, payload: body },
      };
      state = { approved: JSON.stringify(review), url, meetingId, recheck };
      return structuredClone(review);
    }

    function prepare(approved: EffectReview, bearer: string) {
      const step = state;
      state = undefined;
      requireState(!prepared && step && JSON.stringify(approved) === step.approved);
      prepared = true;
      step.recheck();
      const controller = new AbortController();
      const request = wire(step.url, method, controller, bearer, json);
      return reader.prepareMail(grant, controller, async (throttle): Promise<EffectOutcome> => {
        step.recheck();
        try {
          const response = await send(request, throttle);
          // createOrGet documents 200 for an existing meeting returned unchanged and 201 for a new one.
          const expected = reuse && response.status === 200 ? 200 : status;
          const receipt = await effectReceipt(response, request.url, expected);
          if (receipt) return receipt;
          const row = await graphObject(response, expected);
          const lead = organizer(row);
          if (Object.hasOwn(row, "@odata.nextLink") || typeof row.id !== "string" || !id.test(row.id)) return { status: "Unknown" };
          if (reuse) {
            const same = row.externalId === body.externalId && row.subject === body.subject &&
              sameInstant(row.startDateTime, String(body.startDateTime)) && sameInstant(row.endDateTime, String(body.endDateTime)) &&
              lead.id === grant.identity.oid.toLowerCase() && lead.attendees === 0;
            if (same) return { status: "Completed" };
            // An existing meeting that differs from the approval was returned unchanged.
            if (expected === 200 && row.externalId === body.externalId) return { status: "Rejected", conflict: true };
          } else if (create) {
            if (row.subject === body.subject && sameInstant(row.startDateTime, String(body.startDateTime)) &&
                sameInstant(row.endDateTime, String(body.endDateTime)) && lead.id === grant.identity.oid.toLowerCase() &&
                lead.attendees === 0) {
              // Only a verified creation may yield a sealed lookup reference, and only for meetings.online.get.
              // Issuance failure never changes the verified outcome.
              try {
                return { status: "Completed", ...await reader.meetingResult(grant, row.id) };
              } catch {
                return { status: "Completed" };
              }
            }
          } else if (row.id === step.meetingId && Object.entries(changes).every(([key, value]) => row[key] === value)) {
            return { status: "Completed" };
          }
        } catch {
          // A lost or unreadable response cannot disprove a committed change.
        }
        return { status: "Unknown" };
      });
    }
    return { right: op, args: structuredClone(data), lock: digest(["meetings", reuse ? ["createOrGet", data.externalId] : create ? body : data.meetingId]),
      transportRevision: limits, review, prepare };
  }
  return Object.freeze({ right, operation, transport, guidance, preflights, requiresRights, plan, requiresProof: !fresh });
}
