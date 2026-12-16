import { readFileSync } from "node:fs";
import { expect, test } from "vitest";
import { directResult, type Row } from "../src/listener.ts";

const instant = "2026-01-05T12:00:00Z";
const local = { dateTime: "2026-01-05T12:00:00", timeZone: "UTC" };
const emailAddress = { address: "user@example.invalid", name: "Test" };
const body = { content: "Message", contentType: "text" };
const user = { id: "u", displayName: "Person" };
const identity = { user };
const item = { id: "f", name: "File", parentReference: { driveId: "d" }, file: { mimeType: "text/plain" } };
const format = {
  columnWidth: 12.5,
  rowHeight: null,
  horizontalAlignment: "General",
  verticalAlignment: "Top",
  wrapText: false,
  fill: { color: "#ff0000" },
  protection: { formulaHidden: false, locked: null },
  font: { bold: true, italic: false, name: "Calibri", size: 11, color: "#000000" },
  borders: [{ sideIndex: "EdgeTop", style: "Continuous", weight: "Thin", color: "#000000" }],
};
const event = { body, subject: "Sync", start: local, isCancelled: false, attendees: [{ emailAddress }] };
const mail = { subject: "Mail", from: { emailAddress }, isRead: true, body };
const chat = { id: "m", body, from: identity };
const artifact = { id: "m", meetingId: "meeting", createdDateTime: instant, endDateTime: instant };
const page = { id: "p", title: "Notes", level: 1, parentSection: { id: "s", displayName: "Work" } };
const attachment = { id: "image", contentType: "image/png" };
const plan = { id: "p", title: "Plan" };
const task = { ...plan, bucketId: "b", planId: "p", percentComplete: 50 };
const room = { displayName: "Main", emailAddress: "room@example.invalid", capacity: 15 };
const contact = { displayName: "Contact", emailAddresses: [emailAddress] };
const column = { id: "c", name: "Category", choice: { choices: ["One", "Two"] } };
const list = { id: "l", displayName: "Tasks", list: { template: "genericList" } };
const listItem = { id: "1", fields: { Title: "Entry" } };
const site = { id: "s", displayName: "Site", name: "Team" };
const sitePage = { id: "sp", title: "Site page", name: "news.aspx" };
const drive = { id: "d", name: "Documents", driveType: "documentLibrary" };
const label = { id: "l", name: "Public", priority: 0 };
const report = { id: "m", meetingStartDateTime: instant, totalParticipantCount: 4 };
const subscription = { id: "s", expirationDateTime: instant };
const todo = { title: "Go", dueDateTime: local, status: "notStarted", body };
const bucket = { id: "b", name: "Next", planId: "p" };
const group = { id: "g", displayName: "Group", mail: "group@example.invalid" };
const team = { displayName: "Team", tenantId: "tenant" };
const channel = { id: "c", displayName: "Channel" };
const thread = { id: "thread", topic: "News", lastUpdatedDateTime: instant };
const table = { id: "t", name: "Table", showHeaders: true, showTotals: false };
const cells = { address: "Sheet1!A1:C1", values: [[1, false, null]], text: [["1", "FALSE", ""]] };

// Independent examples pin both the family and the envelope. Some get-* operations return collections.
type Example = [names: string, row: Row];
const singles: Example[] = [
  ["get-mail-message get-shared-mailbox-message", mail],
  ["get-mailbox-settings", { timeZone: "UTC", language: { locale: "en-US" } }],
  ["get-calendar-event get-specific-calendar-event", event],
  ["get-outlook-contact", contact],
  ["get-room get-room-list-room", room],
  ["get-room-list", { id: "r", emailAddress: room.emailAddress }],
  ["get-drive-root-item get-drive-item get-channel-files-folder", item],
  ["get-sensitivity-label", label],
  ["get-excel-range get-excel-used-range", cells],
  ["get-excel-range-format", format],
  ["get-excel-table", table],
  ["get-sharepoint-site get-sharepoint-site-by-path", site],
  ["get-sharepoint-site-drive-by-id", drive],
  ["get-sharepoint-site-item", { id: "item", name: "Entry" }],
  ["get-sharepoint-site-page", sitePage],
  ["get-drive-list get-sharepoint-site-list", list],
  ["get-drive-item-list-item get-sharepoint-site-list-item", listItem],
  ["get-sharepoint-site-list-item-version", { id: "1", lastModifiedDateTime: instant }],
  ["get-sharepoint-list-column", column],
  ["get-todo-task", todo],
  ["get-planner-bucket", bucket],
  ["get-planner-plan", plan],
  ["get-planner-task", task],
  ["get-planner-task-details", { description: "Details", previewType: "description" }],
  ["get-chat", thread],
  ["get-chat-message get-channel-message", chat],
  ["get-team", team],
  ["get-team-channel", channel],
  ["get-my-presence get-user-presence", { activity: "InAMeeting", availability: "Busy" }],
  ["get-online-meeting", { id: "m", subject: "Sync", startDateTime: instant }],
  ["get-virtual-event-webinar", { id: "w", displayName: "Launch", startDateTime: local }],
  ["get-meeting-recording get-meeting-transcript", artifact],
  ["get-meeting-attendance-report", report],
  ["get-current-user get-my-manager get-user-manager", { ...user, jobTitle: "Manager" }],
  ["get-my-profile", { id: "u", names: [{ displayName: "Person" }] }],
  ["get-group", group],
  ["get-subscription", subscription],
];
const collections: Example[] = [
  [
    "list-mail-messages list-mail-folder-messages list-mail-folder-messages-delta " +
      "list-shared-mailbox-messages list-shared-mailbox-folder-messages",
    { subject: "Mail", from: { emailAddress }, isRead: true, bodyPreview: "Preview" },
  ],
  ["list-focused-inbox-overrides", { classifyAs: "focused", senderEmailAddress: emailAddress }],
  [
    "list-mail-child-folders list-mail-folders list-shared-mailbox-child-folders " +
      "list-shared-mailbox-folders",
    { displayName: "Inbox", unreadItemCount: 2 },
  ],
  ["list-mail-rules", { displayName: "Rule", isEnabled: true }],
  ["list-outlook-categories", { displayName: "Important", color: "preset1" }],
  [
    "get-calendar-view get-specific-calendar-view list-calendar-event-instances " +
      "list-calendar-events list-calendar-events-delta list-calendar-view-delta " +
      "list-specific-calendar-events get-shared-calendar-view " +
      "get-shared-specific-calendar-view list-shared-calendar-events get-group-calendar-view " +
      "list-group-events",
    event,
  ],
  ["list-calendars list-shared-calendars", { name: "Work", isDefaultCalendar: true }],
  ["list-my-calendar-permissions", { emailAddress, role: "read" }],
  ["list-contact-folder-child-folders list-contact-folders", { id: "c", displayName: "Contacts" }],
  ["list-contact-folder-contacts list-outlook-contacts", contact],
  ["list-room-list-rooms list-rooms", room],
  ["get-drive-delta list-folder-files search-onedrive-files", item],
  ["list-drive-item-versions", { id: "1.0", size: 123 }],
  ["list-drives list-sharepoint-site-drives", drive],
  ["list-sensitivity-labels", label],
  ["search-files", { hitsContainers: [{ hits: [{ resource: item }], total: 1, moreResultsAvailable: false }] }],
  ["list-drive-item-permissions", { roles: ["read"], grantedToV2: identity }],
  ["list-excel-table-rows", { index: 0, values: cells.values }],
  ["list-excel-tables", table],
  ["list-excel-worksheets", { name: "Sheet", position: 1 }],
  ["get-sharepoint-sites-delta search-sharepoint-sites", site],
  ["list-sharepoint-site-items", { id: "item", name: "Entry" }],
  ["list-sharepoint-site-pages", sitePage],
  ["list-trending-insights", { resourceVisualization: { title: "News" }, weight: 1 }],
  ["list-drive-list-columns list-sharepoint-list-columns list-sharepoint-site-columns", column],
  ["list-drive-list-items list-sharepoint-site-list-items list-sharepoint-site-list-items-delta", listItem],
  ["list-sharepoint-list-content-types list-sharepoint-site-content-types", { id: "type", name: "Entry" }],
  ["list-sharepoint-site-list-item-versions", { id: "1", lastModifiedDateTime: instant }],
  ["list-sharepoint-site-lists", list],
  ["list-onenote-notebooks list-sharepoint-site-onenote-notebooks", { displayName: "Book", isShared: false }],
  [
    "list-all-onenote-sections list-onenote-notebook-sections " +
      "list-sharepoint-site-onenote-notebook-sections " +
      "list-sharepoint-site-onenote-section-group-sections",
    { displayName: "Section", parentNotebook: { id: "n" } },
  ],
  ["list-onenote-pages list-onenote-section-pages list-sharepoint-site-onenote-section-pages", page],
  [
    "list-onenote-section-groups list-sharepoint-site-onenote-child-section-groups " +
      "list-sharepoint-site-onenote-notebook-section-groups",
    { displayName: "Group", parentNotebook: { id: "n" } },
  ],
  ["list-todo-checklist-items", { displayName: "Done", isChecked: true }],
  ["list-todo-linked-resources", { displayName: "Related", applicationName: "Mail" }],
  ["list-todo-task-lists list-todo-task-lists-delta", { displayName: "Work", isOwner: true }],
  ["list-todo-tasks", todo],
  ["list-group-planner-plans", plan],
  ["list-plan-buckets", bucket],
  ["list-plan-tasks list-planner-tasks", task],
  ["list-planner-task-messages", { id: "msg", content: "Task message" }],
  ["list-chats", thread],
  ["list-chat-members list-team-members", { displayName: "Test", roles: ["owner"] }],
  ["list-chat-message-hosted-contents list-channel-message-hosted-contents", attachment],
  ["list-channel-message-replies list-channel-messages list-chat-messages", chat],
  ["list-pinned-chat-messages", { id: "pin", message: chat }],
  ["list-joined-teams list-my-associated-teams", team],
  ["list-team-channels", channel],
  ["list-channel-tabs", { id: "tab", displayName: "App" }],
  ["list-custom-emojis", { displayName: "wave", createdDateTime: instant }],
  ["list-my-installed-teams-apps", { id: "install", teamsApp: { displayName: "App" } }],
  ["list-webinar-sessions", { id: "w", subject: "News", startDateTime: instant }],
  ["list-meeting-recordings list-adhoc-call-transcripts list-meeting-transcripts", artifact],
  ["list-meeting-attendance-reports", report],
  ["list-meeting-attendance-records", { identity: user, totalAttendanceInSeconds: 60 }],
  ["list-supported-languages", { displayName: "English", locale: "en-US" }],
  ["list-supported-time-zones", { alias: "UTC", displayName: "Universal" }],
  [
    "list-my-direct-reports list-user-direct-reports list-users list-group-members " +
      "list-group-owners",
    user,
  ],
  ["list-my-memberships", group],
  ["list-relevant-people", { displayName: "Name", scoredEmailAddresses: [{ address: emailAddress.address }] }],
  ["list-group-conversations list-group-threads", { id: "thread", topic: "Work" }],
  ["list-groups", group],
  ["list-subscriptions", subscription],
];

const cases = [singles, collections].flatMap((examples, index) =>
  examples.flatMap(([names, row]) => names.split(" ").map((name) => ({ name, row, list: index === 1 }))),
);
test("each exposed read has a reviewed example", () => {
  const { operations } = JSON.parse(readFileSync(new URL("../../infra/m365-effects.json", import.meta.url), "utf8"));
  const reads = Object.keys(operations).filter((name) => operations[name].effect === "read" && !operations[name].withheld);
  expect(cases.map(({ name }) => name).sort()).toEqual(reads.sort());
  expect(cases).toHaveLength(167);
  const excluded = Object.keys(operations).filter((name) => !reads.includes(name));
  for (const name of [...excluded, "unknown", "toString"])
    for (const data of [{ id: "unknown" }, { value: [{ id: "unknown" }] }])
      expect(() => directResult(name, data)).toThrow(expect.objectContaining({ status: 502 }));
});

const canaries = {
  "@microsoft.graph.downloadUrl": "canary",
  webUrl: "canary",
  joinWebUrl: "canary",
  joinMeetingIdSettings: { passcode: "canary" },
  clientState: "canary",
  attachments: [{ name: "canary" }],
  contentBytes: "canary",
  transcriptContentUrl: "canary",
  recordingContentUrl: "canary",
  metadataContent: "canary",
  content: "canary",
  text: "canary",
  body: { content: "canary" },
};
test.each(cases)("$name projects only its own typed fields and enforces its envelope", ({ name, list, row }) => {
  const raw = { ...canaries, ...row };
  const data = list ? { value: [raw], ...canaries } : raw;
  expect(directResult(name, data)).toStrictEqual(list ? { value: [row] } : row);
  if (list) expect(directResult(name, { value: [] })).toEqual({ value: [] });
  const malformed = list
    ? [row, { value: 1 }, { value: [row, null] }, { value: [row, { hidden: "canary" }] }]
    : [{ hidden: "canary" }, { value: [row] }];
  for (const input of malformed)
    expect(() => directResult(name, input)).toThrow(expect.objectContaining({ status: 502 }));
});

test("closed nested objects exclude extensions, body content and capability fields", () => {
  const extra = { ...canaries, subject: "canary", emailAddress: "canary", values: [["canary"]] };
  const nested = { ...extra, id: "s", displayName: "Work" };
  const result = directResult("list-onenote-pages", { value: [{ ...page, parentSection: nested }] });
  expect(directResult("list-chat-messages", {
    value: [chat, { id: "system", from: { application: nested }, ...canaries, body }],
  })).toStrictEqual({
    value: [chat, { id: "system", from: { application: { id: "s", displayName: "Work" } }, body }],
  });
  expect(result).toStrictEqual({ value: [page] });
  expect(directResult("get-excel-range-format", { font: { ...extra, bold: false } }))
    .toStrictEqual({ font: { bold: false } });
  expect(directResult("get-meeting-transcript", { ...artifact, ...extra })).toStrictEqual(artifact);
  expect(directResult("get-drive-item", { ...item, file: { ...extra, mimeType: "text/plain" } }))
    .toStrictEqual(item);
  expect(directResult("get-excel-range", { values: [["https://private.invalid", "Bearer secret"]] }))
    .toStrictEqual({ values: [["[link or credential omitted]", "[link or credential omitted]"]] });
});
test.each([
  ["get-meeting-recording", { ...artifact, id: { content: "canary" } }],
  ["list-adhoc-call-transcripts", { value: [artifact, { ...artifact, createdDateTime: ["canary"] }] }],
  ["list-onenote-section-pages", { value: [{ ...page, parentSection: { id: { title: "canary" } } }] }],
  ["list-sharepoint-site-onenote-section-pages", { value: [{ ...page, title: ["canary"] }] }],
  ["get-subscription", { id: { id: "canary" } }],
  ["get-meeting-recording", { id: null, content: "canary" }],
  ["get-excel-range-format", { ...format, font: { size: "12" } }],
  ["get-excel-range-format", { wrapText: 1 }],
  ["get-excel-range-format", { columnWidth: Infinity }],
  ["get-excel-range", { values: [[{ text: "canary" }]] }],
  ["get-excel-range", { values: [Array(8193).fill(1)] }],
  ["list-mail-messages", { value: Array(101).fill(mail) }],
  ["list-chat-members", { value: [{ roles: [{ id: "canary" }] }] }],
  ["get-mail-message", { ...mail, from: { emailAddress: { name: ["canary"] } } }],
] as [string, Row][])("%s rejects invalid nested shapes and limits", (name, data) => {
  expect(() => directResult(name, data)).toThrow(expect.objectContaining({ status: 502 }));
});
