import { z } from "zod";
import type { ReadSpec } from "./contracts.ts";
import { GraphError, object } from "./mail.ts";
import { identifiers, type Fields } from "./projection.ts";
import { plainTeamsText } from "./teams-text.ts";

type Policy = {
  resource: string;
  owner?: "userId" | "senderUserId";
  published?: "sharedShift" | "sharedOpenShift" | "sharedDayNote" | "sharedTimeOff";
};
type Family = {
  collection: string;
  policy: Policy;
  list: string;
  get: string;
  summary: Fields;
  detail: Fields;
  labels: readonly [string, string, string];
  selected: readonly [string, string, string];
};
const interval = { startDateTime: "string", endDateTime: "string" } as const;
const label = { displayName: { optional: { nullable: "string" } } } as const;
const slot = { ...interval, openSlotCount: "number" } as const;
const modified = { lastModifiedDateTime: "string" } as const;
const request = { state: "string", senderDateTime: "string" } as const;

// Only direct /teams schedule routes. The shift offer list needs a write
// permission and therefore cannot issue references for the corresponding GET.
const families: readonly Family[] = [
  {
    collection: "shifts", policy: { resource: "shift", owner: "userId", published: "sharedShift" },
    list: "schedule-list-shifts", get: "shift-get",
    summary: { sharedShift: interval }, detail: { sharedShift: { ...interval, ...label } },
    labels: ["List my published shifts", "Ver mis turnos publicados", "自分の公開済みシフトを一覧表示"],
    selected: ["Read the hours and label of my published shift", "Ver el horario y el nombre de mi turno publicado", "自分の公開済みシフトの時間と名前を確認"],
  },
  {
    collection: "openShifts", policy: { resource: "openShift", published: "sharedOpenShift" },
    list: "openshift-list", get: "openshift-get",
    summary: { sharedOpenShift: slot }, detail: { sharedOpenShift: { ...slot, ...label } },
    labels: ["List published open shifts and slot counts", "Ver turnos abiertos publicados y plazas", "公開済みの空きシフトと募集人数を一覧表示"],
    selected: ["Read a published open shift and its label", "Ver un turno abierto publicado y su nombre", "公開済みの空きシフトと名前を確認"],
  },
  {
    collection: "timesOff", policy: { resource: "timeOff", owner: "userId", published: "sharedTimeOff" },
    list: "schedule-list-timesoff", get: "timeoff-get",
    summary: { sharedTimeOff: interval }, detail: modified,
    labels: ["List my published time off", "Ver mis ausencias publicadas", "自分の公開済みの休暇を一覧表示"],
    selected: ["Check when my published time off was updated", "Ver cuándo se actualizó mi ausencia publicada", "自分の公開済みの休暇の更新日時を確認"],
  },
  {
    collection: "dayNotes", policy: { resource: "dayNote", published: "sharedDayNote" },
    list: "schedule-list-daynotes", get: "daynote-get",
    summary: { dayNoteDate: "string" }, detail: { sharedDayNote: { contentType: "string", content: "string" } },
    labels: ["List dates with shared schedule notes", "Ver fechas con notas compartidas del horario", "共有された日別メモの日付を一覧表示"],
    selected: ["Read a shared schedule note as text", "Leer una nota compartida del horario como texto", "共有された日別メモの本文を確認"],
  },
  {
    collection: "schedulingGroups", policy: { resource: "schedulingGroup" },
    list: "schedule-list-schedulinggroups", get: "schedulinggroup-get",
    summary: { displayName: "string" }, detail: { isActive: "boolean" },
    labels: ["List scheduling group names", "Ver los nombres de los grupos de programación", "スケジュールグループ名を一覧表示"],
    selected: ["Check if a scheduling group is active", "Ver si un grupo de programación está activo", "スケジュールグループが有効か確認"],
  },
  {
    collection: "timeOffReasons", policy: { resource: "timeOffReason" },
    list: "schedule-list-timeoffreasons", get: "timeoffreason-get",
    summary: { displayName: "string" }, detail: { isActive: "boolean" },
    labels: ["List the team’s time-off categories", "Ver las categorías de ausencia del equipo", "チームの休暇の種類を一覧表示"],
    selected: ["Check if a time-off category is active", "Ver si una categoría de ausencia está activa", "休暇の種類が有効か確認"],
  },
  {
    collection: "timeCards", policy: { resource: "timeCard", owner: "userId" },
    list: "schedule-list-timecards", get: "timecard-get",
    summary: { state: "string", clockInEvent: { dateTime: "string" } },
    detail: { clockOutEvent: { nullable: { dateTime: "string" } } },
    labels: ["List my time cards and clock-in times", "Ver mis fichajes y horas de entrada", "自分のタイムカードと出勤時刻を一覧表示"],
    selected: ["Check my clock-in and clock-out times", "Consultar mis horas de entrada y salida", "自分の出退勤時刻を確認"],
  },
  {
    collection: "openShiftChangeRequests", policy: { resource: "openShiftChangeRequest", owner: "senderUserId" },
    list: "openshiftchangerequest-list", get: "openshiftchangerequest-get", summary: request, detail: modified,
    labels: ["List my requests for open shifts", "Ver mis solicitudes de turnos abiertos", "自分の空きシフト申請を一覧表示"],
    selected: ["Check the status and update time of my open shift request", "Consultar el estado y la actualización de mi solicitud de turno abierto", "自分の空きシフト申請の状態と更新日時を確認"],
  },
  {
    collection: "swapShiftsChangeRequests", policy: { resource: "swapShiftsChangeRequest", owner: "senderUserId" },
    list: "swapshiftschangerequest-list", get: "swapshiftschangerequest-get", summary: request, detail: modified,
    labels: ["List shift swaps I requested", "Ver los intercambios de turnos que solicité", "自分が申請したシフト交換を一覧表示"],
    selected: ["Check the status and update time of my shift swap request", "Consultar el estado y la actualización de mi solicitud de intercambio", "自分のシフト交換申請の状態と更新日時を確認"],
  },
  {
    collection: "timeOffRequests", policy: { resource: "timeOffRequest", owner: "senderUserId" },
    list: "timeoffrequest-list", get: "timeoffrequest-get", summary: request, detail: { ...modified, ...interval },
    labels: ["List my time-off requests", "Ver mis solicitudes de ausencia", "自分の休暇申請を一覧表示"],
    selected: ["Check the dates and status of my time-off request", "Ver las fechas y el estado de mi solicitud de ausencia", "自分の休暇申請の期間と状態を確認"],
  },
];

const path = "/teams/{team-id}/schedule";
const joined = {
  topic: "teams.shifts", source: "Teams", target: "teams", revision: "1", scope: "Schedule.Read.All",
  effect: "read", version: "v1.0", method: "GET", skipSelect: true,
  args: { teamId: "guid" }, ids: { "team-id": "teamId" },
  consumes: { teamId: { kind: "teams.team", from: ["teams.joined"] } },
  example: { teamId: "00000000-0000-4000-8000-000000000001" },
} as const;

function title([en, es, ja]: Family["labels"], ownPage = false) {
  return { label: { en, es, ja }, terms: "Shifts schedule turnos horario シフト " + [en, es, ja].join(" "),
    description: en.replace(" my ", " your ").replace(" I requested", " you requested") +
      " in a team you joined. Microsoft grants access to schedules across your organization." +
      (ownPage ? " Microsoft can return records for other team members. Only your own records are shown." : "") };
}

type Route = { spec: ReadSpec; policy: Policy };
function pair({ collection, policy, list, get, summary, detail, labels, selected }: Family): Route[] {
  const route = path + "/" + collection;
  const plural = collection.charAt(0).toUpperCase() + collection.slice(1);
  const listOp = "teams.schedule." + collection;
  const itemOp = "teams.schedule." + policy.resource;
  const slot = policy.resource + "-id";
  return [
    { policy, spec: {
      ...joined, ...title(labels, !!policy.owner), op: listOp, paging: "page", path: route,
      operationId: "teams.schedule.List" + plural, documentation: list,
      ...(collection === "timeCards" ? { pagingKey: "$skipToken" as const } : { skipTop: true as const }),
      fields: { id: "id", ...summary }, produces: { field: "id", kind: itemOp },
    } },
    { policy, spec: {
      ...joined, ...title(selected), op: itemOp, paging: "single", path: route + "/{" + slot + "}",
      operationId: "teams.schedule.Get" + plural, documentation: get,
      args: { ...joined.args, entryId: "id" }, ids: { ...joined.ids, [slot]: "entryId" },
      consumes: { ...joined.consumes, entryId: { kind: itemOp, from: [listOp], parents: ["teamId"] } },
      example: { ...joined.example, entryId: "example" }, fields: { id: "id", ...summary, ...detail },
    } },
  ];
}

const routes: readonly Route[] = [
  { policy: { resource: "schedule" }, spec: {
    ...joined, ...title(["Check the schedule status and time zone", "Ver el estado y la zona horaria del horario", "スケジュールの状態とタイムゾーンを確認"]),
    op: "teams.schedule.settings", path, operationId: "teams.GetSchedule", documentation: "schedule-get",
    paging: "single", fields: { enabled: "boolean", timeZone: "string" },
  } },
  ...families.flatMap(pair),
];

export function scheduleSpecs() {
  return routes.map(r => structuredClone(r.spec));
}

// Bind the owner and publication checks to the precise path and projection,
// including the issuer for each parent. An edited descriptor must fail closed.
export function shiftsPolicy(spec: ReadSpec) {
  if (!spec.op.startsWith("teams.schedule.") && !/^\/teams\/[^/]+\/schedule(?:\/|$)/i.test(spec.path) &&
      spec.operationId !== "teams.GetSchedule" && !spec.operationId.startsWith("teams.schedule.")) return;
  const expected = routes.find(r => r.spec.op === spec.op);
  if (!expected || JSON.stringify(expected.spec) !== JSON.stringify(spec)) throw new Error("Invalid Teams schedule contract");
  return Object.freeze(expected.policy);
}

function invalid(): never {
  throw new GraphError("provider_error");
}

const date = z.iso.date();
const timestamp = z.iso.datetime({ offset: true });
function instant(value: unknown) {
  const result = timestamp.safeParse(value);
  if (!result.success) invalid();
  return Date.parse(result.data);
}

function period(value: Record<string, unknown>) {
  if (instant(value.startDateTime) >= instant(value.endDateTime)) invalid();
}

function matches(actual: unknown, expected: unknown) {
  return typeof actual === "string" && typeof expected === "string" && actual.toLowerCase() === expected.toLowerCase();
}

// Pages can contain records for other employees and private draft versions.
// Apply this boundary before issuing references and again on an exact lookup.
export function scheduleRow(policy: Policy, row: unknown, teamId: unknown, identity: { oid?: string; tid?: string } | undefined, detail: boolean) {
  const { resource, owner, published } = policy;
  const type = "microsoft.graph." + resource;
  if (!object(row) || row["@removed"] !== undefined ||
      row["@odata.type"] !== undefined && row["@odata.type"] !== type && row["@odata.type"] !== "#" + type ||
      row.teamId !== undefined && !matches(row.teamId, teamId) ||
      row.teamInfo != null && (!object(row.teamInfo) || !matches(row.teamInfo.teamId, teamId)) ||
      row.tenantId !== undefined && !matches(row.tenantId, identity?.tid)) invalid();
  if (owner) {
    if (!identifiers.guid.safeParse(row[owner]).success) invalid();
    if (row.userInfo != null && (!object(row.userInfo) || !matches(row.userInfo.userId, row[owner]))) invalid();
    if (!matches(row[owner], identity?.oid)) return false;
  }
  if (row.isStagedForDeletion === true) return false;
  if (row.isStagedForDeletion !== undefined && row.isStagedForDeletion !== false) invalid();

  if (published) {
    const shared = row[published];
    if (shared == null) return false;
    if (!object(shared)) invalid();
    if (published === "sharedDayNote") {
      if (!date.safeParse(row.dayNoteDate).success || shared.contentType !== "text") invalid();
      plainTeamsText(shared.content, true);
    } else {
      period(shared);
      if (published === "sharedOpenShift" &&
          (typeof shared.openSlotCount !== "number" || !Number.isSafeInteger(shared.openSlotCount) || shared.openSlotCount < 0)) invalid();
      if (detail && published !== "sharedTimeOff" && shared.displayName != null && shared.displayName !== "") plainTeamsText(shared.displayName);
      if (detail && published === "sharedTimeOff") instant(row.lastModifiedDateTime);
    }
  } else if (resource === "schedule") {
    if (typeof row.timeZone !== "string" || !/^[A-Za-z0-9_+-]+(?:\/[A-Za-z0-9_+-]+){0,2}$/.test(row.timeZone) ||
        row.timeZone.length > 64) invalid();
    try { new Intl.DateTimeFormat("en", { timeZone: row.timeZone }); } catch { invalid(); }
  } else if (resource === "schedulingGroup" || resource === "timeOffReason") {
    plainTeamsText(row.displayName);
  } else if (resource === "timeCard") {
    if (!object(row.clockInEvent) || (row.state !== "clockedIn" && row.state !== "onBreak" && row.state !== "clockedOut")) invalid();
    const start = instant(row.clockInEvent.dateTime);
    if (row.state === "clockedOut") {
      if (!object(row.clockOutEvent) || instant(row.clockOutEvent.dateTime) < start) invalid();
    } else if (row.clockOutEvent != null) invalid();
  } else if (owner === "senderUserId") {
    if (row.state !== "pending" && row.state !== "approved" && row.state !== "declined") invalid();
    instant(row.senderDateTime);
    if (detail) {
      instant(row.lastModifiedDateTime);
      if (resource === "timeOffRequest") period(row);
    }
  } else invalid();
  return true;
}
