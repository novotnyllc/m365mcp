import { z } from "zod";
import { HttpError } from "./http/request.ts";
import type { Row } from "./listener.ts";

// A listener may ignore $select. Strip unknown properties at every level, and
// reject malformed known fields or an unrecognized resource instead of returning {}.
const text = z.string().transform((value) =>
  /(?:https?:|data:|blob:|bearer\s|[?&](?:sig|authkey|access_token|token)=)/i.test(value)
    ? "[link or credential omitted]"
    : value,
);
const number = z.number();
const flag = z.boolean();
const strings = z.array(text);

function fields(shape: Record<string, z.ZodType>) {
  // Graph omits unselected properties and uses null for mixed Excel formatting.
  const entries = Object.entries(shape).map(([key, type]) =>
    [key, key === "id" ? type.optional() : type.nullish()] as const,
  );
  return z.object(Object.fromEntries(entries)).refine((row) => Object.keys(row).length > 0);
}

type Policy = { row: z.ZodType<Row>; list: boolean; select?: string };
const policies = new Map<string, Policy>();
function register(policy: Policy, names: string[]) {
  for (const name of names) {
    if (policies.has(name)) throw Error("Duplicate response policy");
    policies.set(name, policy);
  }
}
function single(row: Policy["row"], ...names: string[]) {
  register({ row, list: false }, names);
}
function collection(row: Policy["row"], ...names: string[]) {
  register({ row, list: true }, names);
}

const named = { id: text, displayName: text };
const dates = { createdDateTime: text, lastModifiedDateTime: text };
const identity = fields(named);
const actor = fields({ user: identity, application: identity });
const emailAddress = fields({ name: text, address: text });
const recipient = fields({ emailAddress });
const body = fields({ contentType: text, content: text });
const dateTime = fields({ dateTime: text, timeZone: text });
const language = fields({ displayName: text, locale: text });

// Mail lists have room for a preview. Full bodies and recipient lists belong
// to the separate detail operations. Inspect strings for links before clipping.
const summary = {
  id: text, subject: text, from: recipient, sender: recipient, receivedDateTime: text,
  isRead: flag, hasAttachments: flag,
  bodyPreview: text.transform((value) => value.length > 255 ? value.slice(0, 254).toWellFormed() + "…" : value),
};
register({ row: fields(summary), list: true, select: Object.keys(summary).join(",") }, [
  "list-mail-messages", "list-mail-folder-messages", "list-mail-folder-messages-delta",
  "list-shared-mailbox-messages", "list-shared-mailbox-folder-messages",
]);
single(fields({
  ...summary, ...dates, body, sentDateTime: text, toRecipients: z.array(recipient),
  ccRecipients: z.array(recipient), parentFolderId: text, conversationId: text, importance: text,
  isDraft: flag, categories: strings,
}), "get-mail-message", "get-shared-mailbox-message");
collection(fields({
  ...named, parentFolderId: text, childFolderCount: number, totalItemCount: number, unreadItemCount: number,
}), "list-mail-folders", "list-mail-child-folders", "list-shared-mailbox-folders", "list-shared-mailbox-child-folders");
collection(fields({ id: text, classifyAs: text, senderEmailAddress: emailAddress }), "list-focused-inbox-overrides");
single(fields({
  timeZone: text, language, dateFormat: text, timeFormat: text,
  automaticRepliesSetting: fields({ status: text, scheduledStartDateTime: dateTime, scheduledEndDateTime: dateTime }),
  workingHours: fields({ daysOfWeek: strings, startTime: text, endTime: text, timeZone: fields({ name: text }) }),
}), "get-mailbox-settings");
collection(fields({ ...named, isEnabled: flag, sequence: number }), "list-mail-rules");
collection(fields({ ...named, color: text }), "list-outlook-categories");

const responseStatus = fields({ response: text, time: text });
const event = fields({
  id: text, ...dates, subject: text, body, bodyPreview: text, start: dateTime, end: dateTime,
  isAllDay: flag, isCancelled: flag, hasAttachments: flag, importance: text, categories: strings,
  location: fields({ displayName: text }), organizer: recipient, responseStatus, type: text,
  attendees: z.array(fields({ emailAddress, type: text, status: responseStatus })),
});
single(event, "get-calendar-event", "get-specific-calendar-event");
collection(event,
  "get-calendar-view", "get-specific-calendar-view", "list-calendar-event-instances",
  "list-calendar-events", "list-calendar-events-delta", "list-calendar-view-delta",
  "list-specific-calendar-events", "get-shared-calendar-view", "get-shared-specific-calendar-view",
  "list-shared-calendar-events", "get-group-calendar-view", "list-group-events",
);
collection(fields({ id: text, name: text, color: text, isDefaultCalendar: flag }), "list-calendars", "list-shared-calendars");
collection(fields({ id: text, emailAddress, role: text }), "list-my-calendar-permissions");
const person = {
  ...named, givenName: text, surname: text, jobTitle: text, department: text, companyName: text,
  officeLocation: text,
};
const phones = { businessPhones: strings, mobilePhone: text };
const contact = fields({ ...person, ...phones, ...dates, emailAddresses: z.array(emailAddress), parentFolderId: text });
single(contact, "get-outlook-contact");
collection(contact, "list-contact-folder-contacts", "list-outlook-contacts");
collection(fields({ ...named, parentFolderId: text }), "list-contact-folder-child-folders", "list-contact-folders");
const place = { ...named, emailAddress: text };
const room = fields({ ...place, capacity: number, building: text, floorNumber: number });
single(room, "get-room", "get-room-list-room");
single(fields(place), "get-room-list");
collection(room, "list-room-list-rooms", "list-rooms");

// Drive, search and SharePoint. No streams, download links or arbitrary list columns.
const parentReference = fields({ id: text, name: text, driveId: text, siteId: text, driveType: text });
const baseItem = { id: text, name: text, description: text, ...dates, createdBy: actor, parentReference };
const drive = fields({ ...baseItem, driveType: text });
single(drive, "get-sharepoint-site-drive-by-id");
collection(drive, "list-drives", "list-sharepoint-site-drives");
const driveItem = fields({
  ...baseItem, size: number, file: fields({ mimeType: text }), folder: fields({ childCount: number }),
});
single(driveItem, "get-drive-item", "get-drive-root-item", "get-channel-files-folder");
collection(driveItem, "get-drive-delta", "list-folder-files", "search-onedrive-files");
collection(fields({ id: text, size: number, lastModifiedDateTime: text }), "list-drive-item-versions");
const label = fields({ ...named, name: text, description: text, priority: number });
single(label, "get-sensitivity-label");
collection(label, "list-sensitivity-labels");
const grantee = fields({ user: identity, group: identity, siteUser: identity, siteGroup: identity });
collection(fields({
  id: text, roles: strings, expirationDateTime: text, grantedTo: grantee, grantedToV2: grantee,
  grantedToIdentities: z.array(grantee), grantedToIdentitiesV2: z.array(grantee),
  link: fields({ type: text, scope: text }),
}), "list-drive-item-permissions");
const hit = z.object({ resource: driveItem, summary: text.nullish() });
const hits = z.object({
  hits: z.array(hit).max(100).optional(), total: z.int().nonnegative().optional(), moreResultsAvailable: flag,
});
collection(z.object({ hitsContainers: z.array(hits).max(100) }), "search-files");
const site = fields({ ...baseItem, displayName: text });
single(site, "get-sharepoint-site", "get-sharepoint-site-by-path");
collection(site, "get-sharepoint-sites-delta", "search-sharepoint-sites");
single(fields(baseItem), "get-sharepoint-site-item");
collection(fields(baseItem), "list-sharepoint-site-items");
const page = fields({ ...baseItem, title: text });
single(page, "get-sharepoint-site-page");
collection(page, "list-sharepoint-site-pages");
collection(fields({
  id: text, lastModifiedDateTime: text, weight: number, resourceVisualization: fields({ title: text, type: text }),
}), "list-trending-insights");
const list = fields({ ...baseItem, displayName: text, list: fields({ template: text }) });
single(list, "get-drive-list", "get-sharepoint-site-list");
collection(list, "list-sharepoint-site-lists");
const columns = fields({ Title: text });
const listItem = fields({ ...baseItem, fields: columns, contentType: fields({ id: text, name: text }) });
single(listItem, "get-drive-item-list-item", "get-sharepoint-site-list-item");
collection(listItem, "list-drive-list-items", "list-sharepoint-site-list-items", "list-sharepoint-site-list-items-delta");
const version = fields({ id: text, lastModifiedDateTime: text, fields: columns });
single(version, "get-sharepoint-site-list-item-version");
collection(version, "list-sharepoint-site-list-item-versions");
const column = fields({
  ...named, name: text, type: text, description: text, required: flag, choice: fields({ choices: strings }),
});
single(column, "get-sharepoint-list-column");
collection(column, "list-drive-list-columns", "list-sharepoint-list-columns", "list-sharepoint-site-columns");
collection(fields({ id: text, name: text, description: text }), "list-sharepoint-list-content-types", "list-sharepoint-site-content-types");

// Excel cells are primitives. A resource-shaped value cannot grant a second projection.
const cell = z.union([text, number, flag, z.null()]);
// Reject impossible replies before validating every cell. Even a matrix of
// single digits needs at least four bytes per cell across the two MCP copies.
const values = z.array(z.unknown()).refine((rows) => {
  let cells = 0;
  return rows.length <= 8192 && rows.every((row) => Array.isArray(row) && (cells += row.length) <= 8192);
}).pipe(z.array(z.array(cell)));
single(fields({
  id: text, address: text, columnCount: number, rowCount: number, values, text: z.array(strings),
}), "get-excel-range", "get-excel-used-range");
single(fields({
  columnWidth: number, rowHeight: number, horizontalAlignment: text, verticalAlignment: text, wrapText: flag,
  fill: fields({ color: text }),
  protection: fields({ formulaHidden: flag, locked: flag }),
  font: fields({ bold: flag, color: text, italic: flag, name: text, size: number, underline: text }),
  borders: z.array(fields({ color: text, sideIndex: text, style: text, weight: text })),
}), "get-excel-range-format");
const table = fields({ id: text, name: text, showHeaders: flag, showTotals: flag, style: text });
single(table, "get-excel-table");
collection(table, "list-excel-tables");
collection(fields({ index: number, values }), "list-excel-table-rows");
collection(fields({ id: text, name: text, position: number, visibility: text }), "list-excel-worksheets");

// OneNote exposes only notebook, section, group and page metadata, including on sites.
collection(fields({ ...named, ...dates, isDefault: flag, isShared: flag, userRole: text }),
  "list-onenote-notebooks", "list-sharepoint-site-onenote-notebooks");
const section = { ...named, ...dates, parentNotebook: identity, parentSectionGroup: identity };
collection(fields({ ...section, isDefault: flag }),
  "list-all-onenote-sections", "list-onenote-notebook-sections", "list-sharepoint-site-onenote-notebook-sections",
  "list-sharepoint-site-onenote-section-group-sections");
collection(fields(section),
  "list-onenote-section-groups", "list-sharepoint-site-onenote-child-section-groups",
  "list-sharepoint-site-onenote-notebook-section-groups");
collection(fields({
  id: text, ...dates, title: text, level: number, order: number, parentNotebook: identity, parentSection: identity,
}), "list-onenote-pages", "list-onenote-section-pages", "list-sharepoint-site-onenote-section-pages");

const todo = fields({
  id: text, ...dates, title: text, body, categories: strings, status: text, importance: text, hasAttachments: flag,
  dueDateTime: dateTime, completedDateTime: dateTime, reminderDateTime: dateTime, startDateTime: dateTime,
});
single(todo, "get-todo-task");
collection(todo, "list-todo-tasks");
collection(fields({ ...named, isChecked: flag, checkedDateTime: text, createdDateTime: text }), "list-todo-checklist-items");
collection(fields({ ...named, applicationName: text }), "list-todo-linked-resources");
collection(fields({ ...named, isOwner: flag, isShared: flag }), "list-todo-task-lists", "list-todo-task-lists-delta");
const bucket = fields({ id: text, name: text, planId: text, orderHint: text });
single(bucket, "get-planner-bucket");
collection(bucket, "list-plan-buckets");
const plan = fields({ id: text, title: text, createdBy: actor, createdDateTime: text });
single(plan, "get-planner-plan");
collection(plan, "list-group-planner-plans");
const plannerTask = fields({
  id: text, title: text, bucketId: text, planId: text, percentComplete: number, priority: number, orderHint: text,
  createdBy: actor, createdDateTime: text, startDateTime: text, completedDateTime: text, dueDateTime: text,
});
single(plannerTask, "get-planner-task");
collection(plannerTask, "list-plan-tasks", "list-planner-tasks");
single(fields({ id: text, description: text, previewType: text }), "get-planner-task-details");
collection(fields({ id: text, content: text, createdBy: actor, createdDateTime: text }), "list-planner-task-messages");

// Teams
const chat = fields({ id: text, chatType: text, topic: text, createdDateTime: text, lastUpdatedDateTime: text, tenantId: text });
single(chat, "get-chat");
collection(chat, "list-chats");
const message = fields({
  id: text, ...dates, subject: text, body, from: actor, messageType: text, chatId: text, importance: text,
  summary: text, channelIdentity: fields({ channelId: text, teamId: text }),
});
single(message, "get-chat-message", "get-channel-message");
collection(message, "list-chat-messages", "list-channel-message-replies", "list-channel-messages");
collection(fields({ id: text, message }), "list-pinned-chat-messages");
collection(fields({ id: text, contentType: text }), "list-chat-message-hosted-contents", "list-channel-message-hosted-contents");
collection(fields({ ...named, roles: strings, userId: text, tenantId: text, email: text }), "list-chat-members", "list-team-members");
const team = fields({ ...named, description: text, createdDateTime: text, tenantId: text });
single(team, "get-team");
collection(team, "list-joined-teams");
collection(fields({ ...named, tenantId: text }), "list-my-associated-teams");
const channel = fields({ ...named, description: text, createdDateTime: text, tenantId: text });
single(channel, "get-team-channel");
collection(channel, "list-team-channels");
single(fields({ id: text, availability: text, activity: text }), "get-my-presence", "get-user-presence");
collection(identity, "list-channel-tabs");
collection(fields({ displayName: text, createdBy: actor, createdDateTime: text }), "list-custom-emojis");
collection(fields({ id: text, teamsApp: identity }), "list-my-installed-teams-apps");

// No join details, credentials, transcripts, recordings or other content.
const meeting = fields({ id: text, subject: text, startDateTime: text, endDateTime: text });
single(meeting, "get-online-meeting");
collection(meeting, "list-webinar-sessions");
single(fields({ ...named, startDateTime: dateTime, endDateTime: dateTime, status: text }), "get-virtual-event-webinar");
const artifact = fields({ id: text, meetingId: text, callId: text, createdDateTime: text, endDateTime: text });
single(artifact, "get-meeting-recording", "get-meeting-transcript");
collection(artifact, "list-meeting-recordings", "list-meeting-transcripts", "list-adhoc-call-transcripts");
const report = fields({ id: text, meetingStartDateTime: text, meetingEndDateTime: text, totalParticipantCount: number });
single(report, "get-meeting-attendance-report");
collection(report, "list-meeting-attendance-reports");
collection(fields({
  id: text, emailAddress: text, identity, role: text, totalAttendanceInSeconds: number,
  attendanceIntervals: z.array(fields({ joinDateTime: text, leaveDateTime: text, durationInSeconds: number })),
}), "list-meeting-attendance-records");

// Profile, directory and groups
const account = fields({ ...person, ...phones, userPrincipalName: text, mail: text });
single(account, "get-current-user", "get-my-manager", "get-user-manager");
collection(account, "list-my-direct-reports", "list-user-direct-reports", "list-users", "list-group-members", "list-group-owners");
single(fields({
  id: text, names: z.array(fields({ displayName: text, givenName: text, surname: text })),
  emails: z.array(fields({ address: text })), languages: z.array(fields({ displayName: text })),
}), "get-my-profile");
collection(language, "list-supported-languages");
collection(fields({ displayName: text, alias: text }), "list-supported-time-zones");
collection(fields({
  ...person, userPrincipalName: text, scoredEmailAddresses: z.array(fields({ address: text })),
}), "list-relevant-people");
const group = fields({ ...named, mail: text, description: text, createdDateTime: text });
single(group, "get-group");
collection(group, "list-groups", "list-my-memberships");
collection(fields({ id: text, topic: text, lastDeliveredDateTime: text, hasAttachments: flag }), "list-group-conversations", "list-group-threads");
const subscription = fields({ id: text, expirationDateTime: text });
single(subscription, "get-subscription");
collection(subscription, "list-subscriptions");

export function directSelect(operation: string) {
  return policies.get(operation)?.select;
}

export function directResult(name: string, data: Row): Row {
  const policy = policies.get(name);
  if (!policy || policy.list !== Object.hasOwn(data, "value")) throw new HttpError(502);
  const project = (input: unknown) => {
    const result = policy.row.safeParse(input);
    if (!result.success) throw new HttpError(502);
    return result.data;
  };
  if (!policy.list) return project(data);
  if (!Array.isArray(data.value) || data.value.length > 100) throw new HttpError(502);
  return { value: data.value.map(project) };
}
