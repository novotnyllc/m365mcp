import { defineRead, type ReadSpec } from "../contracts.ts";
import { eventFields, roleSegment } from "../event-roles.ts";

// Own online meetings only (/me). A calendar event is never treated as an online meeting, and no
// file, drive or calendar route offers alternate access: every meeting ID comes from
// meetings.online.find (the numeric join meeting ID a person types to join), and every report,
// recording and transcript ID comes from a listing of that same meeting. Recording and transcript
// reads exclude standalone meetings created without a calendar event, as documented. Content
// streams, join links, passcodes, content URLs, email addresses and directory identifiers are
// never projected. Virtual appointment client details are not part of these reads.
const shared = { source: "Online meetings", revision: "2", target: "me", effect: "read", version: "v1.0", method: "GET" } as const;
const meetingRef = { kind: "meetings.online", from: ["meetings.online.find"] } as const;
const meeting = {
  args: { meetingId: "id" }, ids: { "onlineMeeting-id": "meetingId" }, consumes: { meetingId: meetingRef },
} as const;
function child(slot: string, arg: string, kind: string, from: string, example: string) {
  return {
    args: { meetingId: "id", [arg]: "id" }, ids: { "onlineMeeting-id": "meetingId", [slot]: arg },
    consumes: { meetingId: meetingRef, [arg]: { kind, from: [from], parents: ["meetingId"] } },
    example: { meetingId: "MEETING_ID", [arg]: example },
  } as const;
}
const report = child("meetingAttendanceReport-id", "reportId", "meetings.attendanceReport", "meetings.attendance.reports", "REPORT_ID");
const recording = child("callRecording-id", "recordingId", "meetings.recording", "meetings.recordings.list", "RECORDING_ID");
const transcript = child("callTranscript-id", "transcriptId", "meetings.transcript", "meetings.transcripts.list", "TRANSCRIPT_ID");
const time = { nullable: "string" } as const;
const artifact = { id: "id", createdDateTime: time, endDateTime: time } as const;
const reportFields = { id: "id", meetingStartDateTime: time, meetingEndDateTime: time, totalParticipantCount: { nullable: "number" } } as const;
const meetingFields = { id: "id", subject: time, startDateTime: time, endDateTime: time, allowedPresenters: time,
  allowRecording: { nullable: "boolean" }, allowTranscription: { nullable: "boolean" }, recordAutomatically: { nullable: "boolean" } } as const;
const transcriptGate = " A tenant administrator can turn off transcript access.";
const scheduled = " Works only for meetings scheduled from a calendar event that haven't expired.";

const specs: readonly ReadSpec[] = [
  {
    ...shared, op: "meetings.online.find", topic: "meetings.online",
    label: { en: "Find meeting by join ID", es: "Buscar reunión por ID de unión", ja: "会議 ID で会議を検索" },
    description: "Find an online meeting you organize or were invited to by its numeric join meeting ID. Some older scheduled meetings have no join meeting ID. The passcode is never returned.",
    terms: "meeting ID reunión 会議 ID join", example: { joinMeetingId: "JOIN_MEETING_ID" }, scope: "OnlineMeetings.Read",
    path: "/me/onlineMeetings", operationId: "me.ListOnlineMeetings", documentation: "onlinemeeting-get", paging: "page",
    skipSelect: true, skipTop: true, args: { joinMeetingId: "id" },
    filter: { field: "joinMeetingIdSettings/joinMeetingId", op: "eq", arg: "joinMeetingId" },
    fields: { ...meetingFields, joinMeetingIdSettings: { joinMeetingId: "id" } }, produces: { field: "id", kind: "meetings.online" },
  },
  {
    ...shared, ...meeting, op: "meetings.online.get", topic: "meetings.online",
    label: { en: "Get online meeting", es: "Ver reunión en línea", ja: "オンライン会議を表示" },
    description: "Get schedule and recording settings for an online meeting you organize or were invited to.",
    terms: "meeting reunión 会議 online", example: { meetingId: "MEETING_ID" }, scope: "OnlineMeetings.Read",
    path: "/me/onlineMeetings/{onlineMeeting-id}", operationId: "me.GetOnlineMeetings", documentation: "onlinemeeting-get",
    paging: "single", fields: meetingFields,
  },
  {
    ...shared, ...meeting, op: "meetings.attendance.reports", topic: "meetings.attendance",
    label: { en: "List attendance reports", es: "Ver informes de asistencia", ja: "出席レポートを表示" },
    description: "List attendance report summaries for one of your online meetings. Microsoft returns at most the 50 most recent reports.",
    terms: "attendance asistencia 出席 report", example: { meetingId: "MEETING_ID" }, scope: "OnlineMeetingArtifact.Read.All",
    path: "/me/onlineMeetings/{onlineMeeting-id}/attendanceReports", operationId: "me.onlineMeetings.ListAttendanceReports",
    documentation: "meetingattendancereport-list", paging: "page", fields: reportFields,
    produces: { field: "id", kind: "meetings.attendanceReport" },
  },
  {
    ...shared, ...report, op: "meetings.attendance.report", topic: "meetings.attendance",
    label: { en: "Get attendance report", es: "Ver informe de asistencia", ja: "出席レポートの詳細" },
    description: "Get one attendance report summary for one of your online meetings. Channel meetings are not supported.",
    terms: "attendance asistencia 出席 report", scope: "OnlineMeetingArtifact.Read.All",
    path: "/me/onlineMeetings/{onlineMeeting-id}/attendanceReports/{meetingAttendanceReport-id}",
    operationId: "me.onlineMeetings.GetAttendanceReports", documentation: "meetingattendancereport-get", paging: "single",
    fields: reportFields,
  },
  {
    ...shared, ...report, op: "meetings.attendance.records", topic: "meetings.attendance",
    label: { en: "List attendance records", es: "Ver registros de asistencia", ja: "出席記録を表示" },
    description: "List who attended one meeting session, with display name, meeting role, join and leave times and total time.",
    terms: "attendees asistentes 出席者 attendance", scope: "OnlineMeetingArtifact.Read.All",
    path: "/me/onlineMeetings/{onlineMeeting-id}/attendanceReports/{meetingAttendanceReport-id}/attendanceRecords",
    operationId: "me.onlineMeetings.attendanceReports.ListAttendanceRecords", documentation: "attendancerecord-list", paging: "page",
    fields: { role: time, totalAttendanceInSeconds: { nullable: "number" },
      identity: { nullable: { displayName: time } },
      attendanceIntervals: [{ joinDateTime: time, leaveDateTime: time, durationInSeconds: { nullable: "number" } }] },
  },
  {
    ...shared, ...meeting, op: "meetings.recordings.list", topic: "meetings.recordings",
    label: { en: "List meeting recordings", es: "Ver grabaciones de reunión", ja: "会議の録画を表示" },
    description: "List recording times for one of your online meetings. Recording content is not included." + scheduled,
    terms: "recording grabación 録画", example: { meetingId: "MEETING_ID" }, scope: "OnlineMeetingRecording.Read.All",
    path: "/me/onlineMeetings/{onlineMeeting-id}/recordings", operationId: "me.onlineMeetings.ListRecordings",
    documentation: "onlinemeeting-list-recordings", paging: "page", fields: artifact, produces: { field: "id", kind: "meetings.recording" },
  },
  {
    ...shared, ...recording, op: "meetings.recordings.get", topic: "meetings.recordings",
    label: { en: "Get meeting recording", es: "Ver grabación de reunión", ja: "会議の録画の詳細" },
    description: "Get the times of one recording from one of your online meetings. Recording content is not included." + scheduled,
    terms: "recording grabación 録画", scope: "OnlineMeetingRecording.Read.All",
    path: "/me/onlineMeetings/{onlineMeeting-id}/recordings/{callRecording-id}",
    operationId: "me.onlineMeetings.GetRecordings", documentation: "callrecording-get", paging: "single", fields: artifact,
  },
  {
    ...shared, ...meeting, op: "meetings.transcripts.list", topic: "meetings.transcripts",
    label: { en: "List meeting transcripts", es: "Ver transcripciones de reunión", ja: "会議の文字起こしを表示" },
    description: "List transcript times for one of your online meetings. Transcript text is not included." + scheduled + transcriptGate,
    terms: "transcript transcripción 文字起こし", example: { meetingId: "MEETING_ID" }, scope: "OnlineMeetingTranscript.Read.All",
    path: "/me/onlineMeetings/{onlineMeeting-id}/transcripts", operationId: "me.onlineMeetings.ListTranscripts",
    documentation: "onlinemeeting-list-transcripts", paging: "page", fields: artifact, produces: { field: "id", kind: "meetings.transcript" },
  },
  {
    ...shared, ...transcript, op: "meetings.transcripts.get", topic: "meetings.transcripts",
    label: { en: "Get meeting transcript", es: "Ver transcripción de reunión", ja: "会議の文字起こしの詳細" },
    description: "Get the times of one transcript from one of your online meetings. Transcript text is not included." + scheduled + transcriptGate,
    terms: "transcript transcripción 文字起こし", scope: "OnlineMeetingTranscript.Read.All",
    path: "/me/onlineMeetings/{onlineMeeting-id}/transcripts/{callTranscript-id}",
    operationId: "me.onlineMeetings.GetTranscripts", documentation: "calltranscript-get", paging: "single", fields: artifact,
  },
  {
    ...shared, ...transcript, op: "meetings.transcripts.content", topic: "meetings.transcripts",
    label: { en: "Read meeting transcript text", es: "Leer el texto de la transcripción", ja: "会議の文字起こしテキストを読む" },
    description: "Read the text of one transcript, with speaker names, from an online meeting you organized or were invited to on the calendar." +
      " The text is limited in size. Not available if a tenant administrator turned off transcript access or speaker attribution." + scheduled,
    terms: "transcript text speakers texto oradores 文字起こし 発言者", scope: "OnlineMeetingTranscript.Read.All",
    path: "/me/onlineMeetings/{onlineMeeting-id}/transcripts/{callTranscript-id}/content",
    operationId: "me.onlineMeetings.GetTranscriptsContent", documentation: "calltranscript-get", paging: "single",
    binary: "transcript", fields: { text: "string" },
  },
];


// Webinars and town halls the signed-in user organizes or co-organizes. The only entry point is a
// closed role lookup (see event-roles.ts); every event, session and report ID downstream is a
// protected reference bound to its parents. Attendance is documented as organizer or co-organizer
// only. Registrant lists, presenter emails and bios, join and registration links are never read.
type EventKind = "webinars" | "townhalls";
const names: Record<EventKind, { en: string; es: string; ja: string; slot: string; arg: string }> = {
  webinars: { en: "webinar", es: "seminario web", ja: "ウェビナー", slot: "virtualEventWebinar-id", arg: "webinarId" },
  townhalls: { en: "town hall", es: "reunión general", ja: "タウンホール", slot: "virtualEventTownhall-id", arg: "townhallId" },
};
const settingsPage: Record<EventKind, string> = {
  webinars: "virtualeventwebinarregistrationconfiguration-get", townhalls: "virtualeventtownhallregistrationconfiguration-get",
};
const zoned = { nullable: { dateTime: "string", timeZone: "string" } } as const;
const maybe = <T>(field: T) => ({ optional: { nullable: field } }) as const;
const sessionFields = { id: "guid", subject: time, startDateTime: zoned, endDateTime: zoned,
  allowRecording: { nullable: "boolean" }, allowTranscription: { nullable: "boolean" } } as const;
const eventReport = { ...reportFields, id: "guid" } as const;
const attendee = { role: time, totalAttendanceInSeconds: { nullable: "number" }, identity: { nullable: { displayName: time } },
  attendanceIntervals: [{ joinDateTime: time, leaveDateTime: time, durationInSeconds: { nullable: "number" } }] } as const;
const organizerOnly = " Only the organizer or a co-organizer can read attendance.";

function eventReads(kind: EventKind): ReadSpec[] {
  const n = names[kind];
  const base = "/solutions/virtualEvents/" + kind;
  const op = "meetings." + kind + ".";
  const event = { kind: "meetings." + (kind === "webinars" ? "webinar" : "townhall"), from: [op + "organizer", op + "coOrganizer"] };
  const session = { kind: event.kind + "Session", from: [op + "sessions"], parents: [n.arg] };
  const report = { kind: event.kind + "AttendanceReport", from: [op + "attendanceReports"], parents: [n.arg, "sessionId"] };
  const own = { ...shared, target: "solutions", topic: "meetings.events", source: "Webinars and town halls" } as const;
  const inEvent = {
    ...own, args: { [n.arg]: "virtualEventId" as const }, ids: { [n.slot]: n.arg }, consumes: { [n.arg]: event },
    example: { [n.arg]: "00000000-0000-4000-8000-000000000001@00000000-0000-4000-8000-000000000002" },
  };
  const inSession = {
    ...inEvent, args: { ...inEvent.args, sessionId: "guid" as const }, ids: { ...inEvent.ids, "virtualEventSession-id": "sessionId" },
    consumes: { ...inEvent.consumes, sessionId: session }, example: { ...inEvent.example, sessionId: "00000000-0000-4000-8000-000000000003" },
  };
  const inReport = {
    ...inSession, args: { ...inSession.args, reportId: "guid" as const },
    ids: { ...inSession.ids, "meetingAttendanceReport-id": "reportId" }, consumes: { ...inSession.consumes, reportId: report },
    example: { ...inSession.example, reportId: "00000000-0000-4000-8000-000000000004" },
  };
  const label = (en: string, es: string, ja: string) => ({ en, es, ja });
  const roleRead = (role: "organizer" | "coOrganizer"): ReadSpec => ({
    ...own, op: op + role, path: base + "/" + roleSegment(role), operationId: "solutions.virtualEvents." + kind + ".getByUserRole",
    documentation: kind === "webinars" ? "virtualeventwebinar-getbyuserrole" : "virtualeventtownhall-getbyuserrole",
    scope: "VirtualEvent.Read", paging: "page", skipSelect: true, skipTop: true, example: {}, fields: eventFields[kind],
    produces: { field: "id", kind: event.kind },
    label: role === "organizer"
      ? label("List " + n.en + "s I organize", "Ver " + n.es + " que organizo", "主催している" + n.ja + "を表示")
      : label("List " + n.en + "s I co-organize", "Ver " + n.es + " que coorganizo", "共同開催している" + n.ja + "を表示"),
    description: "List " + n.en + "s where you are the " + (role === "organizer" ? "organizer" : "co-organizer") +
      ", with title, status, audience and schedule. Requires administrator consent for virtual events.",
    terms: n.en + " " + n.es + " " + n.ja + (role === "organizer" ? " organizer organizador 主催" : " co-organizer coorganizador 共同開催"),
  });
  return [roleRead("organizer"), roleRead("coOrganizer"),
    { ...inEvent, op: op + "get", path: base + "/{" + n.slot + "}", operationId: "solutions.virtualEvents.Get" + (kind === "webinars" ? "Webinars" : "Townhalls"),
      documentation: kind === "webinars" ? "virtualeventwebinar-get" : "virtualeventtownhall-get", scope: "VirtualEvent.Read",
      paging: "single", skipSelect: true, fields: eventFields[kind],
      label: label("Get " + n.en + " details", "Ver detalles de " + n.es, n.ja + "の詳細を表示"),
      description: "Get the title, status, audience and schedule of a " + n.en + " you organize or co-organize.",
      terms: n.en + " " + n.es + " " + n.ja + " details detalles 詳細" },
    { ...inEvent, op: op + "sessions", path: base + "/{" + n.slot + "}/sessions",
      operationId: "solutions.virtualEvents." + kind + ".ListSessions", documentation: "virtualevent-list-sessions",
      scope: "VirtualEvent.Read", paging: "page", skipSelect: true, skipTop: true, fields: sessionFields,
      produces: { field: "id", kind: session.kind },
      label: label("List " + n.en + " sessions", "Ver sesiones de " + n.es, n.ja + "のセッションを表示"),
      description: "List the sessions of a " + n.en + " you organize or co-organize, with subject, schedule and recording settings.",
      terms: n.en + " sessions sesiones セッション" },
    { ...inSession, op: op + "session", path: base + "/{" + n.slot + "}/sessions/{virtualEventSession-id}",
      operationId: "solutions.virtualEvents." + kind + ".GetSessions", documentation: "virtualeventsession-get",
      scope: "VirtualEvent.Read", paging: "single", skipSelect: true, fields: sessionFields,
      label: label("Get " + n.en + " session", "Ver una sesión de " + n.es, n.ja + "のセッションの詳細"),
      description: "Get the subject, schedule and recording settings of one " + n.en + " session.",
      terms: n.en + " session sesión セッション 詳細" },
    { ...inSession, op: op + "attendanceReports", path: base + "/{" + n.slot + "}/sessions/{virtualEventSession-id}/attendanceReports",
      operationId: "solutions.virtualEvents." + kind + ".sessions.ListAttendanceReports", documentation: "meetingattendancereport-list",
      scope: "OnlineMeetingArtifact.Read.All", paging: "page", fields: eventReport, produces: { field: "id", kind: report.kind },
      label: label("List " + n.en + " attendance reports", "Ver informes de asistencia de " + n.es, n.ja + "の出席レポートを表示"),
      description: "List attendance report summaries for one " + n.en + " session." + organizerOnly,
      terms: n.en + " attendance asistencia 出席 report" },
    { ...inReport, op: op + "attendanceReport",
      path: base + "/{" + n.slot + "}/sessions/{virtualEventSession-id}/attendanceReports/{meetingAttendanceReport-id}",
      operationId: "solutions.virtualEvents." + kind + ".sessions.GetAttendanceReports", documentation: "meetingattendancereport-get",
      scope: "OnlineMeetingArtifact.Read.All", paging: "single", fields: eventReport,
      label: label("Get " + n.en + " attendance report", "Ver un informe de asistencia de " + n.es, n.ja + "の出席レポートの詳細"),
      description: "Get one attendance report summary for a " + n.en + " session." + organizerOnly,
      terms: n.en + " attendance asistencia 出席 report 詳細" },
    { ...inReport, op: op + "attendanceRecords",
      path: base + "/{" + n.slot + "}/sessions/{virtualEventSession-id}/attendanceReports/{meetingAttendanceReport-id}/attendanceRecords",
      operationId: "solutions.virtualEvents." + kind + ".sessions.attendanceReports.ListAttendanceRecords",
      documentation: "attendancerecord-list", scope: "OnlineMeetingArtifact.Read.All", paging: "page", fields: attendee,
      label: label("List " + n.en + " attendees", "Ver asistentes de " + n.es, n.ja + "の出席者を表示"),
      description: "List who attended one " + n.en + " session, with display name, role, join and leave times and total time." + organizerOnly,
      terms: n.en + " attendees asistentes 出席者" },
    { ...inEvent, op: op + "presenters", path: base + "/{" + n.slot + "}/presenters",
      operationId: "solutions.virtualEvents." + kind + ".ListPresenters", documentation: "virtualevent-list-presenters",
      scope: "VirtualEvent.Read", paging: "page", skipSelect: true, skipTop: true,
      fields: { identity: { nullable: { displayName: time } }, presenterDetails: maybe({ company: time, jobTitle: time }) },
      label: label("List " + n.en + " presenters", "Ver presentadores de " + n.es, n.ja + "の発表者を表示"),
      description: "List presenter names, companies and job titles for a " + n.en + " you organize or co-organize.",
      terms: n.en + " presenters presentadores 発表者" },
    { ...inEvent, op: op + "registrationSettings", path: base + "/{" + n.slot + "}/registrationConfiguration",
      operationId: "solutions.virtualEvents." + kind + ".GetRegistrationConfiguration", documentation: settingsPage[kind],
      scope: "VirtualEvent.Read", paging: "single", skipSelect: true,
      fields: { capacity: maybe("number"), isManualApprovalEnabled: maybe("boolean"), isWaitlistEnabled: maybe("boolean") },
      label: label("Get " + n.en + " registration settings", "Ver configuración de registro de " + n.es, n.ja + "の登録設定を表示"),
      description: "Get capacity, approval and waitlist settings for registration to a " + n.en + ". The registration link is not included.",
      terms: n.en + " registration settings registro 登録 設定" },
    { ...inEvent, op: op + "registrationQuestions", path: base + "/{" + n.slot + "}/registrationConfiguration/questions",
      operationId: "solutions.virtualEvents." + kind + ".registrationConfiguration.ListQuestions",
      documentation: "virtualeventregistrationconfiguration-list-questions", scope: "VirtualEvent.Read", paging: "page",
      skipSelect: true, skipTop: true,
      fields: { displayName: maybe("string"), label: maybe("string"), isRequired: maybe("boolean"), answerInputType: maybe("string"),
        answerChoices: maybe(["string"]) },
      label: label("List " + n.en + " registration questions", "Ver preguntas de registro de " + n.es, n.ja + "の登録の質問を表示"),
      description: "List the questions people answer when registering for a " + n.en + ". Answers are not included.",
      terms: n.en + " registration questions preguntas 質問" },
  ];
}

export const reads = specs.map(spec => defineRead(spec));

// Build-only until the consent surface reviews the meetings.events topic and its
// administrator-consented VirtualEvent.Read scope. Not part of the registry.
export const eventReadContracts = [...eventReads("webinars"), ...eventReads("townhalls")].map(spec => defineRead(spec));
