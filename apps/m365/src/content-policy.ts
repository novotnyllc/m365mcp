import { scopedContent } from "./scoped-choices.ts";

import { textFunctions } from "@m365mcp/graph/src/text-functions.ts";

// Checked against the compiler's field schema, not operation names, labels or live data.
// New strings and mixed-type cells need a metadata review or a separate content decision.
const metadata = new Set(`
  activity actor.application.displayName actor.user.displayName allowedPresenters applicationName
  assignments.assignedDateTime attendanceIntervals.joinDateTime attendanceIntervals.leaveDateTime
  availability availabilityView businessPhones categories chatType checkedDateTime classifyAs color
  companyName completedDateTime completedDateTime.dateTime completedDateTime.timeZone contentType
  contentType.name createdDateTime dateFormat daysOfWeek defaultLanguageTag deletedDateTime deletedTime
  displayName driveType dueDateTime dueDateTime.dateTime dueDateTime.timeZone emailAddress emailAddresses.address
  emphasis end.dateTime end.timeZone endDateTime endTime entityType error eventType file.mimeType finishDate flag.flagStatus
  format identity.displayName importance jobTitle labels.languageTag labels.name language.locale languageTag
  languageTags lastActionDateTime lastModifiedDateTime lastUpdatedDateTime layout list.template
  localizedNames.languageTag localizedNames.name mail maxSharedWorkLocationDetails mediaType meetingEndDateTime meetingStartDateTime
  membershipType messageType mobilePhone name newData.completedDateTime newData.dueDateTime
  newData.startDateTime newData.title occurredDateTime oldData.completedDateTime oldData.dueDateTime
  oldData.startDateTime oldData.title originalStart pageLayout proficiency promotionKind recurrence.pattern.daysOfWeek
  recurrence.pattern.firstDayOfWeek recurrence.pattern.index recurrence.pattern.type recurrence.range.endDate
  recurrence.range.recurrenceTimeZone recurrence.range.startDate recurrence.range.type references.type
  relationship responseStatus.response role roles scheduleId scheduledEndDateTime.dateTime scheduledEndDateTime.timeZone
  scheduledStartDateTime.dateTime scheduledStartDateTime.timeZone scope scoredEmailAddresses.address
  senderEmailAddress.address sharingLevel showAs source start.dateTime start.timeZone startDate startDateTime
  startDateTime.dateTime startDateTime.timeZone startTime status style tag timeFormat timeZone
  timeZone.name title type visibility wellKnownName wellknownListName workLocationType
`.trim().split(/\s+/));
for (let i = 1; i <= 25; i++) metadata.add("categoryDescriptions.category" + i);

const specificMetadata = new Map<string, string[]>([
  ["teams.myChat", ["viewpoint.lastMessageReadDateTime"]],
  ["sharepoint.lists.activity", ["activityDateTime"]],
  ["sharepoint.items.activity", ["activityDateTime"]],
  ["sharepoint.sites.views", ["incompleteData.missingDataBeforeDateTime"]],
  ["sharepoint.sites.weekViews", ["incompleteData.missingDataBeforeDateTime"]],
  ["mail.shared.preview", ["receivedDateTime"]],
  ["calendar.self.eventPermission", ["allowedRoles"]],
  ["calendar.self.permission", ["allowedRoles"]],
  ["people.colleague.languages.detail", ["spoken", "written", "reading"]],
  ["people.colleague.positions.detail", ["detail.startMonthYear", "detail.endMonthYear"]],
  ["people.colleague.education.detail", ["completionMonthYear"]],
  ["people.colleague.certifications.detail", ["startDate", "endDate"]],
  ["people.colleague.awards.detail", ["issuedDate"]],
  ["people.colleague.patents.detail", ["issuedDate"]],
  ["people.colleague.publications.detail", ["publishedDate"]],
  ["tasks.planner.requirements", ["checklist.lastModifiedDateTime", "references.lastModifiedDateTime"]],
  ["tasks.planner.personalActivity", ["lastAccessedInPastDay"]],
  ["mail.folders.delta", ["marker", "parentMarker"]],
  ["mail.messages.delta", ["marker"]],
  ["mail.notes.delta", ["marker"]],
  ["people.profile.positions.select", ["detail.jobTitle"]],
  ["people.profile.education.select", ["institution.displayName"]],
  ["people.contacts.followUp", ["flag.dueDateTime.dateTime", "flag.dueDateTime.timeZone"]],
  ["people.contacts.folderFollowUp", ["flag.dueDateTime.dateTime", "flag.dueDateTime.timeZone"]],
  ["people.suggestions.favorites", ["mailboxType"]],
  ["people.profile.account", ["countryCode", "userPersona"]],
  ["people.profile.addresses", ["detail.type", "detail.city", "detail.state", "detail.countryOrRegion"]],
  ["people.profile.anniversaries", ["date"]],
  ["people.profile.webAccounts", ["service.name"]],
  ["people.profile.emails", ["address"]],
  ["people.profile.phones", ["number"]],
  ["people.profile.positions", ["detail.jobTitle", "detail.company.displayName"]],
  ["people.profile.education", ["institution.displayName", "program.displayName"]],
  ["people.profile.certifications", ["issuedDate", "issuingAuthority"]],
  ["people.profile.awards", ["issuedDate", "issuingAuthority"]],
  ["people.profile.patents", ["issuedDate"]],
  ["people.profile.publications", ["publishedDate", "publisher"]],
  ["excel.range.format.get", ["horizontalAlignment", "verticalAlignment"]],
  ["excel.range.font.get", ["underline"]],
  ["excel.range.borders.list", ["sideIndex", "weight"]],
  ["excel.table.sort.get", ["method"]],
]);

for (const op of ["calendar.personal.reminders", "calendar.mailbox.reminders", "calendar.self.reminders"]) {
  specificMetadata.set(op, ["eventStartTime", "eventEndTime", "reminderFireTime"].flatMap(field => [field + ".dateTime", field + ".timeZone"]));
}
for (const key of ["suggestions", "selfSuggestions"]) {
  specificMetadata.set("calendar.availability." + key, ["meetingTimeSuggestions.start", "meetingTimeSuggestions.end"]);
}
for (const action of ["select", "detail"]) {
  specificMetadata.set("people.colleague.account." + action, ["preferredLanguageTag.locale"]);
  specificMetadata.set("people.colleague.addresses." + action, ["detail.type", "detail.countryOrRegion"]);
}
for (const location of ["shared", "sharepoint"]) specificMetadata.set("files." + location + ".default.delta", ["marker"]);
for (const column of ["siteFormat", "listFormat"]) {
  specificMetadata.set("sharepoint.columns." + column, [
    "number.decimalPlaces", "number.displayAs", "dateTime.displayAs", "dateTime.format", "currency.locale",
  ]);
}
for (const part of ["verticalPartsAt", "columnPartsAt", "verticalPartAtIndex", "columnPartAtIndex"]) {
  specificMetadata.set("sharepoint.pages." + part, ["kind"]);
}

// Only these summaries and the sessions below treat a subject as metadata.
// Other subject-bearing reads need a separate, explicit content decision.
for (const id of [
  "calendar.groups.events", "calendar.groups.event", "calendar.groups.view", "calendar.groups.instances",
  "calendar.personal.events", "calendar.personal.event", "calendar.personal.view", "calendar.personal.instances",
  "calendar.personal.namedEvents", "calendar.personal.namedEvent", "calendar.personal.namedView", "calendar.personal.namedInstances",
  "calendar.shared.events", "calendar.shared.event", "calendar.shared.view", "calendar.shared.instances",
  "mail.notes.list", "mail.notes.get", "mail.folders.messages", "mail.folders.message", "mail.messages.targets",
  "mail.shared.messages", "mail.shared.message", "meetings.online.find", "meetings.online.get",
]) specificMetadata.set(id, ["subject"]);

for (const field of ["positions", "education", "certifications", "awards", "patents", "publications"]) {
  const reviewed = specificMetadata.get("people.profile." + field);
  if (!reviewed) throw new Error("Missing profile projection");
  specificMetadata.set("people.colleague." + field, reviewed);
}

// A workbook cell may contain text even when the column has numeric values.
// Keep those paths distinct from scalar strings, including displayed cell text.
const grid = ["address", "text", "cell:values", "cell:formulas", "cell:numberFormat"];
const columnOptions = ["choice.choices", "choice.displayAs"];
const partTitle = ["data.title", "data.dataVersion"];
const messageFields = ["text", "mentions.mentionText", "attachments.name", "attachments.contentType"];
const content = new Map<string, string[]>([
  ["calendar.personal.reminders", ["eventSubject"]],
  ["excel.drive.range", grid],
  ["excel.worksheet.usedRange.get", grid],
  ["excel.worksheet.range.get", grid],
  ["excel.table.range.get", grid],
  ["excel.table.headerRowRange.get", grid],
  ["excel.table.dataBodyRange.get", grid],
  ["excel.table.totalRowRange.get", grid],
  ["excel.table.rows.list", ["cell:values"]],
  ["people.profile.notes", ["displayName"]],
  ["mail.messages.delta", ["subject"]],
  ["mail.notes.delta", ["subject"]],
  ["tasks.todo.attachmentText", ["text"]],
  ["tasks.planner.requirements", ["checklist.title", "references.alias"]],
  ["tasks.planner.details", ["description", "checklist.title", "references.alias"]],
  ["tasks.planner.comments", ["text"]],
  ["teams.chat", ["topic"]],
  ["teams.myChatMessage", messageFields],
  ["teams.chatMessage", messageFields],
  ["teams.post", messageFields],
  ["teams.reply", messageFields],
  ["sharepoint.columns.listColumn", columnOptions],
  ["sharepoint.columns.listTypeColumn", columnOptions],
  ["sharepoint.columns.siteColumn", columnOptions],
  ["sharepoint.columns.siteTypeColumn", columnOptions],
  ["sharepoint.pages.parts", partTitle],
  ["sharepoint.pages.verticalParts", partTitle],
  ["sharepoint.pages.columnParts", partTitle],
  ["sharepoint.pages.part", partTitle],
  ["sharepoint.items.title", ["fields.Title"]],
  ["onenote.resource", ["text", "base64"]],
  ["onenote.sharedResource", ["text", "base64"]],
  ["onenote.text", ["text"]],
  ["onenote.sharedText", ["text"]],
  ["meetings.transcripts.content", ["text"]],
  ["files.document.docx", ["text"]],
  ["files.document.pptx", ["text"]],
  ["files.document.xlsx", ["text"]],
  ["files.textRange", ["base64"]],
  ["people.contacts.image", ["base64"]],
  ["people.contacts.folderImage", ["base64"]],
  ["people.profile.image", ["base64"]],
]);

for (const location of ["groups", "sites", "me"]) {
  const prefix = "onenote." + location + ".";
  const sections = ["sectionGroups", "sections"];
  const pages = ["pages"];
  if (location !== "me") {
    sections.push("notebookGroups", "notebookSections", "childGroups", "groupSections", "sectionGroup", "section");
    pages.push("sectionPages", "page");
  }
  for (const name of sections) specificMetadata.set(prefix + name, ["parentNotebook.displayName", "parentSectionGroup.displayName"]);
  for (const name of pages) {
    specificMetadata.set(prefix + name, ["parentNotebook.displayName", "parentSection.displayName"]);
    content.set(prefix + name, ["title"]);
  }
}

for (const name of ["account", "addresses", "anniversaries", "notes", "webAccounts", "websites",
  "names", "emails", "phones", "positions", "education", "projects", "certifications", "awards", "interests",
  "patents", "publications", "skills", "languages"]) {
  specificMetadata.set("people.profile." + name + ".visibility", ["allowedAudiences"]);
}
// Only the declared functions returning text can project a string value.
// Numeric and Boolean results retain the ordinary scalar projection.
for (const [name, spec] of Object.entries(textFunctions)) {
  if (spec.result === "text") content.set("excel.functions." + name, ["value"]);
}
for (const name of ["conversations", "threads", "thread", "conversationThreads", "conversationThread"]) {
  specificMetadata.set("mail.groups." + name, ["lastDeliveredDateTime"]);
  content.set("mail.groups." + name, ["topic"]);
}
for (const name of ["posts", "post", "conversationPosts", "conversationPost"]) {
  specificMetadata.set("mail.groups." + name, ["receivedDateTime"]);
}

for (const family of ["meetings.webinars.", "meetings.townhalls."]) {
  const time = ["endDateTime.dateTime", "endDateTime.timeZone"];
  for (const operation of ["organizer", "coOrganizer", "get"]) specificMetadata.set(family + operation, ["audience", ...time]);
  for (const operation of ["session", "sessions"]) specificMetadata.set(family + operation, ["subject", ...time]);
  specificMetadata.set(family + "presenters", ["presenterDetails.company", "presenterDetails.jobTitle"]);
  specificMetadata.set(family + "registrationQuestions", ["answerInputType"]);
  content.set(family + "registrationQuestions", ["label", "answerChoices"]);
}

for (const id of ["contact", "folderContact", "childContact"]) specificMetadata.set("people.personal." + id, ["department"]);
for (const key of ["people.contacts", "people.personal"]) {
  specificMetadata.set(key + ".folderChanges", ["marker", "parentMarker"]);
  specificMetadata.set(key + ".changes", ["marker"]);
}
specificMetadata.set("tasks.planner.self.activity", ["lastAccessedInPastDay"]);
for (const origin of ["drives", "me", "users"]) specificMetadata.set("files.owner." + origin + ".delta", ["marker"]);
for (const key of ["calendar.delta", "calendar.selfDelta"]) {
  for (const selector of ["calendars", "mailboxEvents", "defaultEvents", "namedEvents", "groupedEvents", "view", "namedView"]) {
    specificMetadata.set(key + "." + selector, ["marker"]);
  }
}

export function contentProjection(op: string, projection: string, separate = false): boolean {
  const expected = new Set(scopedContent(op) ?? content.get(op));
  const individual = expected.size > 0;
  if (individual && !separate) throw new Error("Separate content permission required");
  function visit(value: unknown, path: string) {
    if (value === "cell" || value === "string") {
      if (expected.delete(value === "cell" ? "cell:" + path : path)) return;
      if (value === "string" && (metadata.has(path) || specificMetadata.get(op)?.includes(path))) return;
      throw new Error("Unreviewed content field");
    } else if (Array.isArray(value)) {
      for (const field of value) visit(field, path);
    } else if (value && typeof value === "object") {
      for (const [key, field] of Object.entries(value)) {
        const child = key === "optional" || key === "nullable" ? path : path ? path + "." + key : key;
        visit(field, child);
      }
    }
  }
  visit(JSON.parse(projection), "");
  if (expected.size) throw new Error("Content projection changed");
  return individual;
}
