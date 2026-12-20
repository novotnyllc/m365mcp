import { checkVocabulary, vocabularyPolicy, vocabularyProbe } from "./site-vocabulary.ts";
import { placementBoundary, placementIndex, placementPolicy, placementRow } from "./site-placement.ts";
import { driveDeltaRow } from "./file-delta.ts";
import { driveHelpers, driveWorkbookPolicy } from "./workbook-drive.ts";
import { createHash } from "node:crypto";
import { z } from "zod";
import { GraphError, object, type Operation } from "./mail.ts";
import { fieldName, identifier, identifiers, projection, type Fields } from "./projection.ts";
import { validateAvailability, meetingPolicy, meetingQuery } from "./calendar-availability.ts";
import { attachmentLabelPolicy, checkCalendarOwner, ownedCalendarItem, ownerChecks, projectCalendarAttachment } from "./calendar-metadata.ts";
import { calendarChecks, calendarWindow, namedCalendar, schedulePolicy, scheduleQuery, smtp, smtpList, windowDays, occurrenceSegment, reminderLiteral, reminderSegment, typedReminderSegment, windowPath } from "./calendar-guard.ts";
import { scheduleRow, shiftsPolicy } from "./teams-schedule.ts";
import { accessSegment, checkHostedType, checkTeamsView, customSection, teamsMessage, tenantParticipant, validateTeams } from "./teams-text.ts";
import { checkTaskSelf, projectTodoMetadata } from "./task-self.ts";
import { checkPlannerParent, plannerPredicate, plannerQuery, checkTaskContainer, isTaskDelta, taskContainerPolicy, taskRow, validateTaskData, type TaskData } from "./task-data.ts";
import { siteNavigationPolicy, siteNavigationQuery, siteNavigationRow } from "./site-navigation.ts";
import { branch, checkSiteBranch, siteBranchPolicy } from "./site-term-branches.ts";
import { checkGeneralTerm, generalGroupEvidence, generalTermPolicy } from "./general-terms.ts";
import { checkLibrarySite, libraryItem, pagePart, sitePolicy, siteQuery } from "./site-guard.ts";
import { validateSelfCalendar } from "./calendar-self.ts";
import { calendarDeltaRow, validateCalendarDelta } from "./calendar-delta.ts";
import { contactsDeltaRow, contactsDeltaSelect, validateContactsDelta } from "./contacts-delta.ts";
import { mailDeltaRow, mailDeltaSelect, validateMailDelta } from "./mail-delta.ts";
import { sharingPolicy, sharingProbe, sharingRow } from "./file-sharing.ts";
import { libraryPolicy, type Library } from "./file-locations.ts";
import { noteLocation, recentSegment, verifyNoteLocation } from "./onenote-locations.ts";
import { groupMailPolicy } from "./group-mail.ts";
import { checkProfileSummary, profileContentType, profileSummaryPolicy } from "./people-summary.ts";
import { photoPolicy, checkPhoto, photoSize } from "./people-photo.ts";
import { validatePersonalPeople } from "./personal-people.ts";
import { reportingUsers } from "./shared-people.ts";
import { sharedPolicy, type Workload } from "./shared-peer.ts";
import { checkInboxPreview, inboxSegment, mailboxProbe, memberAccount, memberDigest, memberFields, sharedMailPolicy } from "./shared-mail.ts";
import { attachmentHelpers, attachmentParent, folderAttachment } from "./attachment-parent.ts";
import { mediaSpec, type Media } from "./media.ts";
import { checkDriveHit, driveLiteral, driveQuery, searchSegment, validateDriveSearch } from "./drive-search.ts";
import { ownerPolicy, ownerRow } from "./file-owner.ts";
import { exactRootName, namedRoot, namedSegment, rootName, rootNamePolicy } from "./root-name.ts";
import { fileChecks, rootChecks, rootEvidence } from "./file-evidence.ts";
import { a1, addressSegment, checkCells, validateNameProducer, workbookAsset, workbookName, workbookSelection } from "./workbook-selection.ts";
import { validateCalculation, workbookFields, workbookHelpers } from "./workbook.ts";
import { referenceExample, referencePattern, validateConsumers, type ReferenceRules } from "./references.ts";
import { eventRoleRoute } from "./event-roles.ts";

const inputs = {
  ...identifiers,
  a1, smtp, smtpList, workbookName, photoSize,
  text: z.string().min(1).max(256).regex(/^[^\p{Cc}\p{Cs}]+$/u),
  boolean: z.boolean(),
  integer: z.int(),
  number: z.number().min(-1e307).max(1e307),
  dateTime: z.iso.datetime({ offset: true }),
};
export type Arg = keyof typeof inputs;
type Bindings = Readonly<Record<string, string>>;
export type ReadSpec = ReferenceRules & {
  op: string; topic: string; source: string; label: Operation["label"]; description: string;
  terms: string; example: Record<string, unknown>; revision: string; scope: string; target: string; effect: "read";
  version: "v1.0" | "beta"; path: string; operationId: string; documentation: string;
  fields: Fields; paging: "single" | "page"; args?: Readonly<Record<string, Arg>>; ids?: Bindings;
} & (
  { method: "GET"; driveSearch?: true; mailAttachmentParent?: true; taskData?: TaskData; binary?: Media; skipSelect?: true; skipTop?: true; pagingKey?: "$skip" | "$skiptoken" | "$skipToken";
    outlookDelta?: "contacts" | "calendar"; ownCalendar?: true;
    library?: Library; mailDelta?: true; groupMail?: true; sharedMailbox?: true; sharedMailboxMember?: true; sharedMember?: Workload; sharedResource?: Workload;
    taskSelf?: true; ownPlanner?: true; ownPeople?: true; teamsText?: true; teamsUser?: true; teamsSelf?: true;
    calendarWindow?: true; calendarShared?: boolean;
    workbook?: true; expandParent?: "parentNotebook" | "parentSectionGroup" | "parentSection";
    siteSearch?: true; listTitle?: true;
    tenantSite?: true; termSet?: true; ownNotebook?: true; sharedNotebook?: true; customContactFolder?: true;
    channelToken?: true; rootEvidence?: true; ownDrive?: true; localItem?: true; workbookEvidence?: true; fileEvidence?: true;
    matchArgs?: Bindings; filter?: { field: string; op: "eq" | "ge" | "le"; arg: string } } |
  { method: "POST"; workbook?: true; schedule?: true; ownAvailability?: true; meetingTimes?: true; sideEffectFree: string; body: Bindings }
);

function requireSpec(valid: unknown): asserts valid {
  if (!valid) throw new Error("Invalid Graph read contract");
}

function literal(value: unknown, type: Arg | undefined) {
  return typeof value === "string" && type !== "dateTime" ? "'" + value.replaceAll("'", "''") + "'" : String(value);
}

function matches(actual: unknown, expected: unknown, type: Arg | undefined, op: "eq" | "ge" | "le") {
  if (type === "dateTime" && typeof actual === "string" && typeof expected === "string") {
    if (!inputs.dateTime.safeParse(actual).success) return false;
    actual = Date.parse(actual);
    expected = Date.parse(expected);
  }
  if (op === "eq") return actual === expected;
  return typeof actual === "number" && typeof expected === "number" &&
    (op === "ge" ? actual >= expected : actual <= expected);
}

function property(value: unknown, parts: string[]) {
  for (const part of parts) value = object(value) && Object.hasOwn(value, part) ? value[part] : undefined;
  return value;
}

// The group is absent from the single-set URL. Require it as a sealed
// ancestor of the selected set and verify the expanded relationship.
const setPath = "/sites/{site-id}/termStore/sets/{set-id}";
function validateTermSet(spec: Extract<ReadSpec, { method: "GET" }>) {
  const { siteId, groupId, setId } = spec.consumes ?? {};
  const sites = ["sharepoint.sites.followed", "sharepoint.sites.root", "sharepoint.sites.get"];
  requireSpec(spec.termSet === true && spec.op === "sharepoint.taxonomy.set" && spec.path === setPath &&
    spec.operationId === "sites.termStore.GetSets" && spec.documentation === "termstore-set-get" &&
    spec.version === "v1.0" && spec.scope === "TermStore.Read.All" && spec.paging === "single" &&
    !spec.skipSelect && !spec.filter && !spec.expandParent && spec.matchArgs?.["parentGroup.id"] === "groupId" &&
    Object.keys(spec.matchArgs).length === 1 && spec.fields.id === "guid" &&
    Object.keys(spec.fields).every(key => ["id", "localizedNames", "createdDateTime"].includes(key)) &&
    spec.produces?.kind === spec.op && spec.produces.field === "id" &&
    spec.ids?.["site-id"] === "siteId" && spec.ids["set-id"] === "setId" &&
    spec.args?.siteId === "siteId" && spec.args.groupId === "guid" && spec.args.setId === "guid" &&
    siteId?.kind === "sharepoint.site" && !siteId.parents?.length && siteId.from.every(op => sites.includes(op)) &&
    groupId?.kind === "sharepoint.taxonomy.groups" && groupId.from.length === 1 && groupId.from[0] === groupId.kind &&
    groupId.parents?.length === 1 && groupId.parents[0] === "siteId" &&
    setId?.kind === "sharepoint.taxonomy.sets" && setId.from.length === 1 && setId.from[0] === setId.kind &&
    setId.parents?.length === 2 && setId.parents.includes("siteId") && setId.parents.includes("groupId"));
}

// The documented /me URL omits the drive ID. Bind the root to a selected
// own business drive, then corroborate the drive and realm on the response.
function validateRoot(spec: ReadSpec) {
  const drive = spec.consumes?.driveId;
  requireSpec(spec.method === "GET" && spec.rootEvidence === true && spec.op === "files.drive.root.get" &&
    spec.path === "/me/drive/root" && spec.operationId === "v1.0:api/driveitem-get.md#GET /me/drive/root" &&
    spec.version === "v1.0" && spec.documentation === "driveitem-get" && spec.scope === "Files.Read" &&
    spec.paging === "single" && spec.localItem === true && !spec.skipSelect && !spec.filter &&
    spec.fields.id === "driveItemId" && Object.keys(spec.fields).length === 1 &&
    spec.produces?.field === "id" && spec.produces.kind === "files.driveRoot" &&
    spec.args?.driveId === "driveId" && spec.matchArgs?.["parentReference.driveId"] === "driveId" &&
    Object.keys(spec.matchArgs).length === 1 && drive?.kind === "files.drive" && drive.from.length === 1 &&
    drive.from[0] === "files.drives.list" && !drive.global && !drive.parents?.length);
}

// These two documented beta selectors have no reviewed /me equivalent.
// Resolve the sole slot from the checked account, never from caller input.
function validateOwnPlanner(spec: ReadSpec) {
  const tasks = spec.op === "tasks.planner.unifiedAssigned";
  const collection = tasks ? "tasks_v2" : "plans_v2";
  const fields = { id: "id", displayName: "string", ...(tasks && { status: { nullable: "string" } }) };
  requireSpec(spec.method === "GET" && spec.ownPlanner === true && spec.version === "beta" &&
    (tasks || spec.op === "tasks.planner.unifiedPlans") && spec.target === "users" && spec.scope === "Tasks.Read" &&
    spec.path === "/users/{user-id}/planner/" + collection && spec.documentation === "planneruser-list-" + collection &&
    spec.operationId === (tasks ? "users.planner.ListTasks_v2" : "users.planner.ListPlans_v2") &&
    spec.paging === "page" && !spec.skipTop && !spec.skipSelect && !spec.pagingKey && !spec.filter &&
    !spec.matchArgs && !spec.expandParent && !spec.consumes && !Object.keys(spec.args ?? {}).length &&
    !Object.keys(spec.ids ?? {}).length && JSON.stringify(spec.fields) === JSON.stringify(fields) &&
    spec.produces?.field === "id" && spec.produces.kind === (tasks ? "tasks.planner.unifiedTask" : "tasks.planner.unifiedPlan"));
}

function parameters(spec: ReadSpec) {
  validateTeams(spec);
  const photo = photoPolicy(spec);
  if (!photo) validatePersonalPeople(spec);
  const { args = {}, ids = {} } = spec;
  const bound = new Set<string>();
  const planner = plannerQuery(spec);
  if (planner) bound.add(planner.key);
  const ownerFile = ownerPolicy(spec, bound);
  const shared = sharedPolicy(spec, bound);
  const library = libraryPolicy(spec, bound);
  const lookup = library?.history?.lookup ?? ownerFile?.action;
  const named = lookup === "byName" || lookup !== "search" && lookup !== "delta" && rootNamePolicy(spec, bound);
  const notes = noteLocation(spec);
  if (notes?.recent) bound.add("includePersonalNotebooks");
  const vocabulary = vocabularyPolicy(spec, bound);
  const groupMail = spec.method === "GET" && spec.groupMail === true ? groupMailPolicy(spec) : undefined;
  if ("groupMail" in spec || spec.op.startsWith("mail.groups.") || spec.op.startsWith("calendar.membership.") || spec.op === "tasks.planner.membershipPlans" ||
      spec.produces?.kind.startsWith("mail.group") || spec.produces?.kind.startsWith("calendar.membership.") ||
      Object.values(spec.consumes ?? {}).some(rule => rule.kind.startsWith("mail.group") || rule.kind.startsWith("calendar.membership.")) ||
      /^\/me\/memberOf(?:\/|$)|^\/groups\/[^/]+(?:$|\/(?:members|owners|conversations|threads|posts)(?:\/|$))/i.test(spec.path)) {
    requireSpec(vocabulary?.owned || groupMail || library?.library === "shared" || notes?.boundary?.authority === "mail.groups.memberships");
  }
  const placement = placementPolicy(spec, bound);
  const shape: Record<string, z.ZodType> = {};
  const types: string[] = [];
  for (const [key, type] of Object.entries(args)) {
    requireSpec(fieldName(key) && Object.hasOwn(inputs, type) &&
      !/^((account|tenant|profile|grant|client)(Id)?|revision|rev|op|url|path|method|version|scope|cursor|limit|filter)$/i.test(key));
    // Only two external selectors enter dedicated lookup routes: a meeting
    // join code or a known contacts folder under a verified member.
    if (identifier(type) && !Object.hasOwn(spec.consumes ?? {}, key) && !(shared?.knownFolder && key === "knownFolder")) {
      requireSpec(key === "joinMeetingId" && type === "id" && spec.method === "GET" &&
        spec.op === "meetings.online.find" && spec.path === "/me/onlineMeetings" && spec.version === "v1.0" &&
        spec.operationId === "me.ListOnlineMeetings" && spec.documentation === "onlinemeeting-get" &&
        spec.scope === "OnlineMeetings.Read" && spec.paging === "page" && spec.skipSelect && spec.skipTop &&
        spec.filter?.field === "joinMeetingIdSettings/joinMeetingId" && spec.filter.op === "eq" && spec.filter.arg === key &&
        spec.produces?.kind === "meetings.online" && spec.produces.field === "id");
    }
    if (type === "workbookName") requireSpec(spec.method === "GET" && spec.workbook && ids.name === key);
    if (type === "a1") requireSpec(key === "address" && spec.method === "GET" && spec.workbook);
    if (type === "number") requireSpec(spec.method === "POST" && spec.workbook);
    if (type === "smtp" && !(spec.method === "GET" && (spec.sharedMailboxMember || spec.sharedMember))) requireSpec(key === "email" && spec.method === "GET" && spec.path === "/users" &&
      spec.version === "v1.0" && spec.documentation === "user-list" && spec.scope === "User.ReadBasic.All" &&
      spec.filter?.field === "mail" && spec.filter.arg === key && spec.filter.op === "eq" &&
      spec.fields.mail === "string" && !spec.skipSelect && Object.keys(spec.fields).every(k => k === "mail" || k === "displayName"));
    if (type === "smtpList") requireSpec(spec.method === "POST" &&
      (spec.schedule && key === "schedules" || spec.meetingTimes && key === "attendees"));
    const range = spec.method === "GET" && (spec.binary === "textRange" || spec.binary === "textDownload");
    shape[key] = placement && key === "index" ? z.int().min(0).max(placement.maximumIndex) : named && key === "name" ? rootName :
      spec.method === "GET" && (spec.binary === "noteResource" || spec.binary === "noteLocationResource") && key === "index" ? z.int().min(1).max(10) :
      range && key === "offset" ? z.int().nonnegative() : range && key === "length" ?
      z.int().min(1).max(8192) : spec.method === "GET" && (spec.driveSearch || lookup === "search") && key === "q" ? driveQuery :
      spec.method === "GET" && spec.siteSearch && key === "query" ? siteQuery : inputs[type];
    const scalar = type === "integer" ? "number" : type === "boolean" || type === "number" ? type : "string";
    types.push(key + ":" + (type === "smtpList" ? "string[]" : scalar));
  }
  const slots = new Set<string>();
  let cells: "range" | "row" | undefined;
  const parts = spec.path.split("/");
  requireSpec(parts.shift() === "" && fieldName(spec.target) && parts[0] === spec.target);
  sitePolicy(spec, bound);
  const navigation = siteNavigationPolicy(spec, bound);
  generalTermPolicy(spec);
  siteBranchPolicy(spec);
  if (spec.target === "termStore" && args.groupId) bound.add("groupId");
  if ("taskSelf" in spec || /^tasks\.(?:planner|todo)\.self\./.test(spec.op) ||
      /^\/users\/[^/]+\/todo\//i.test(spec.path) || spec.path === "/users/{user-id}/planner") {
    checkTaskSelf(spec);
  } else if ("ownPlanner" in spec || spec.op === "tasks.planner.unifiedAssigned" || spec.op === "tasks.planner.unifiedPlans" ||
      /^\/users\/[^/]+\/planner\//i.test(spec.path)) {
    validateOwnPlanner(spec);
  }
  if (spec.path === "/me/drive/root" || spec.op === "files.drive.root.get" ||
      spec.produces?.kind === "files.driveRoot" || "rootEvidence" in spec) {
    validateRoot(spec);
    bound.add("driveId");
  }
  const window = windowPath(spec);
  const sharedMailboxHelpers = sharedMailPolicy(spec, bound);
  if (spec.path === "/users") requireSpec(args.email === "smtp");
  const binaryHelpers = spec.method === "GET" && spec.binary !== undefined && !ownerFile ? mediaSpec(spec, bound) : undefined;
  if (spec.op === "tasks.todo.attachmentText" || spec.operationId === "me.todo.lists.tasks.GetAttachmentsContent" ||
      spec.path === "/me/todo/lists/{todoTaskList-id}/tasks/{todoTask-id}/attachments/{attachmentBase-id}/$value") {
    requireSpec(spec.method === "GET" && spec.binary === "todoText");
  }
  if (spec.path === "/me/onenote/resources/{onenoteResource-id}/content" || spec.operationId === "me.onenote.GetResourcesContent") {
    requireSpec(spec.method === "GET" && spec.binary === "noteResource");
  }
  const roleLookup = eventRoleRoute(spec);
  if (spec.method === "GET" && spec.driveSearch !== undefined) {
    validateDriveSearch(spec);
    bound.add("q");
  }
  for (const segment of parts) {
    if (placement && segment === "{webpart-index}") continue;
    if (notes?.recent && segment === recentSegment) continue;
    if (photo && segment === "{profilePhoto-id}") {
      bound.add("size");
      continue;
    }
    if (named && (segment === "root:" || segment === "{item-path}")) continue;
    if ((spec.method === "GET" ? ownerFile?.self || spec.taskSelf || spec.ownPlanner || spec.ownPeople || spec.ownCalendar : spec.ownAvailability) && segment === "{user-id}") continue;
    if (spec.method === "GET" && spec.teamsSelf && (segment === "{user-id}" || segment === accessSegment)) continue;
    if (window === "utc" && (segment === occurrenceSegment || segment === reminderSegment || segment === typedReminderSegment)) continue;
    if (sharedMailboxHelpers && segment === inboxSegment) continue;
    if (spec.method === "GET" && (spec.driveSearch || lookup === "search") && segment === searchSegment) continue;
    if (spec.method === "GET" && spec.workbook && segment === addressSegment) continue;
    if (segment === "{onenoteResource-id}" && spec.method === "GET" && (spec.binary === "noteResource" || spec.binary === "noteLocationResource")) continue;
    if (segment === "$value" && spec.method === "GET" && (spec.binary === "photo" || spec.binary === "todoText")) continue;
    if (roleLookup && segment === roleLookup && segment === parts.at(-1)) continue;
    if (/^[a-zA-Z][a-zA-Z0-9_.-]*$/.test(segment)) continue;
    const slot = /^\{([a-zA-Z][\w-]*|id\|name)\}$/.exec(segment)?.[1];
    requireSpec(slot && Object.hasOwn(ids, slot));
    const key = ids[slot];
    requireSpec(key && (identifier(args[key]) || args[key] === "workbookName") && (spec.consumes?.[key] ||
      shared?.knownFolder && slot === "contactFolder-id" && key === "knownFolder"));
    if (slot === "id|name") requireSpec(args[key] === "bracedGuid" || spec.workbook && args[key] === "id");
    slots.add(slot);
    bound.add(key);
  }
  requireSpec(slots.size === Object.keys(ids).length);
  if (folderAttachment(spec)) {
    requireSpec(spec.method === "GET" && spec.mailAttachmentParent);
  }
  if (spec.path === setPath || spec.op === "sharepoint.taxonomy.set") requireSpec(spec.method === "GET" && spec.termSet);
  if (spec.op.startsWith("excel.functions.")) requireSpec(spec.method === "POST" && spec.workbook);
  if (parts.some(part => part.toLowerCase() === "workbook")) requireSpec(spec.workbook);
  const driveWorkbook = spec.workbook && spec.target === "drives";
  if (spec.op.startsWith("excel.drive.") || spec.produces?.kind.startsWith("excel.drive.") ||
      Object.values(spec.consumes ?? {}).some(rule => rule.kind.startsWith("excel.drive."))) requireSpec(driveWorkbook);
  if (driveWorkbook) cells = driveWorkbookPolicy(spec, bound);
  if (spec.workbook !== undefined) {
    const { driveId, driveItemId } = spec.consumes ?? {};
    requireSpec(spec.workbook === true && (spec.version === "v1.0" || spec.method === "GET") && spec.scope === "Files.ReadWrite" &&
      ids["driveItem-id"] === "driveItemId" && args.driveId === "driveId" && args.driveItemId === "driveItemId" &&
      driveId?.kind === "files.drive" && driveId.from.length === 1 && driveId.from[0] === "files.drives.list" &&
      !driveId.parents?.length && driveItemId?.kind === "files.driveItem" &&
      driveItemId.from.every(op => op === "files.drive.root.children.list" || op === "files.drive.item.children.list" ||
        op === namedRoot && spec.op === "excel.worksheets.list") &&
      driveItemId.parents?.length === 1 && driveItemId.parents[0] === "driveId");
    bound.add("driveId");
  }
  if (spec.method === "POST") {
    requireSpec(!("filter" in spec) && spec.sideEffectFree?.trim() && object(spec.body));
    if (spec.workbook) validateCalculation(spec);
    if (spec.schedule !== undefined || spec.path.endsWith("/getSchedule")) {
      requireSpec(spec.schedule === true && (spec.ownAvailability || spec.path === "/me/calendar/getSchedule") && spec.documentation === "calendar-getschedule" &&
        spec.paging === "page" && args.schedules === "smtpList" && args.startDateTime === "dateTime" &&
        args.endDateTime === "dateTime" && Object.keys(spec.body).length === 3 && spec.body.schedules === "schedules" &&
        spec.body.startTime === "startDateTime" && spec.body.endTime === "endDateTime" &&
        Object.keys(spec.fields).length === 2 && spec.fields.scheduleId === "string" && spec.fields.availabilityView === "string");
    }
    for (const [name, key] of Object.entries(spec.body)) {
      requireSpec(fieldName(name) && Object.hasOwn(args, key));
      bound.add(key);
    }
  } else {
    requireSpec(!("body" in spec) && (spec.skipSelect === undefined || spec.skipSelect === true));
    requireSpec(spec.skipTop === undefined || (spec.skipTop === true && spec.paging === "page"));
    requireSpec(spec.pagingKey === undefined || (spec.paging === "page" &&
      ["$skip", "$skiptoken", "$skipToken"].includes(spec.pagingKey)));
    if (window) {
      bound.add("startDateTime");
      bound.add("endDateTime");
    }
    if (spec.calendarShared !== undefined) {
      requireSpec(typeof spec.calendarShared === "boolean" && spec.paging === "page" && !spec.filter &&
        (spec.ownCalendar || spec.path === "/me/calendars" || /^\/me\/calendarGroups\/\{[\w-]+\}\/calendars$/.test(spec.path)) &&
        Object.values(ids).every(key => args[key] === "id" && spec.consumes?.[key]) &&
        spec.produces?.field === "id" && spec.fields.id === "id");
    }
    if (spec.workbook && !driveWorkbook) {
      requireSpec(!spec.filter && !spec.matchArgs);
      if (spec.version === "beta" || Object.hasOwn(ids, "name") || Object.hasOwn(ids, "id") || spec.path.endsWith("/workbook/comments")) {
        cells = workbookAsset(spec);
      } else if (Object.hasOwn(ids, "id|name")) cells = workbookSelection(spec, bound);
      else requireSpec(spec.paging === "page" && ["worksheets", "tables", "names"].some(suffix =>
        spec.path === "/me/drive/items/{driveItem-id}/workbook/" + suffix));
    }
    if (spec.channelToken !== undefined) {
      requireSpec(spec.channelToken === true && spec.pagingKey === "$skiptoken" &&
        spec.path === "/teams/{team-id}/channels/{channel-id}/messages" &&
        spec.documentation === "channel-list-messages" && args[ids["team-id"] ?? ""] === "guid" &&
        args[ids["channel-id"] ?? ""] === "teamsChannelId");
    }
    if (spec.termSet !== undefined) {
      if (spec.target !== "termStore" && !vocabulary) validateTermSet(spec);
      bound.add("groupId");
    }
    if (spec.tenantSite !== undefined) {
      requireSpec(spec.tenantSite === true && spec.fields.id === "siteId" && !spec.fields.sharepointIds &&
        (vocabulary?.action === "root" || ["/me/followedSites", "/sites", "/sites/root", "/sites/{site-id}", "/sites/{site-id}/sites"].includes(spec.path)));
    }
    if (spec.expandParent !== undefined) {
      const parent = spec.expandParent;
      const pattern = /^\/me\/onenote\/(notebooks|sectionGroups|sections)\/\{([\w-]+)\}\/(sectionGroups|sections|pages)$/;
      const [, group, slot, child] = pattern.exec(spec.path) ?? [];
      requireSpec(group && slot && (group === "sections") === (child === "pages") &&
        parent === (group === "notebooks" ? "parentNotebook" : group === "sections" ? "parentSection" : "parentSectionGroup") &&
        spec.matchArgs?.[parent + ".id"] === ids[slot] && !spec.fields[parent]);
    }
    if (spec.customContactFolder !== undefined) {
      requireSpec(spec.customContactFolder === true && spec.version === "beta" && !spec.fields.wellKnownName &&
        !spec.skipSelect && spec.scope === "Contacts.Read" && spec.fields.id === "id" &&
        (spec.paging === "page" ? spec.path === "/me/contactFolders" && spec.produces?.kind === "people.folder" :
          spec.path === "/me/contactFolders/{contactFolder-id}" && spec.consumes?.folderId?.kind === "people.folder"));
    }
    if (spec.sharedNotebook !== undefined) {
      requireSpec(spec.sharedNotebook === true && !spec.ownNotebook && !spec.filter && !spec.fields.userRole &&
        (spec.paging === "page" ? spec.path === "/me/onenote/notebooks" :
          /^\/me\/onenote\/notebooks\/\{[\w-]+\}$/.test(spec.path)));
    }
    if (spec.ownNotebook !== undefined) {
      requireSpec(spec.ownNotebook === true && !spec.filter && !spec.fields.userRole &&
        (spec.paging === "page" ? spec.path === "/me/onenote/notebooks" :
          /^\/me\/onenote\/notebooks\/\{[\w-]+\}$/.test(spec.path)));
    }
    if (spec.ownDrive !== undefined) {
      requireSpec(spec.ownDrive === true && spec.path === "/me/drives" && spec.fields.id === "driveId" &&
        spec.produces?.field === "id" && !spec.fields.owner);
    }
    if (!named && spec.fileEvidence !== undefined) {
      const folder = spec.consumes?.driveItemId;
      requireSpec(spec.fileEvidence === true && spec.localItem && !spec.skipSelect &&
        spec.version === "v1.0" && spec.scope === "Files.Read" && spec.paging === "page" &&
        spec.documentation === "driveitem-list-children" && spec.ids?.["drive-id"] === "driveId" &&
        spec.consumes?.driveId?.from.join() === "files.drives.list" &&
        (spec.op === "files.drive.root.children.list" ?
          spec.path === "/drives/{drive-id}/root/children" && !folder &&
          spec.operationId === "v1.0:resources/onedrive.md#GET /drives/{}/root/children" :
          spec.op === "files.drive.item.children.list" && spec.operationId === "drives.items.ListChildren" &&
          spec.path === "/drives/{drive-id}/items/{driveItem-id}/children" && spec.ids["driveItem-id"] === "driveItemId" &&
          folder?.kind === "files.driveItem" && folder.parents?.join() === "driveId" && !folder.global &&
          folder.from.every(op => op === "files.drive.root.children.list" || op === "files.drive.item.children.list")) &&
        spec.produces?.kind === "files.driveItem" && spec.produces.field === "id" && spec.fields.id === "driveItemId" &&
        fileChecks.every(key => ["id", "name", "size"].includes(key) || !spec.fields[key]) &&
        spec.consumes?.driveId?.kind === "files.drive" && spec.matchArgs?.["parentReference.driveId"] === "driveId");
    }
    if (spec.workbookEvidence !== undefined) {
      requireSpec(spec.workbookEvidence === true && spec.localItem && !spec.skipSelect &&
        spec.produces?.kind === "files.driveItem" && spec.produces.field === "id" && spec.fields.id === "driveItemId" &&
        !spec.fields.eTag && !spec.fields.file && !spec.fields.package && spec.consumes?.driveId?.kind === "files.drive" &&
        spec.matchArgs?.["parentReference.driveId"] === "driveId");
    }
    if (spec.localItem !== undefined && !spec.rootEvidence && spec.op !== libraryItem) {
      const drive = spec.matchArgs?.["parentReference.driveId"];
      const slot = /^\/drives\/\{([\w-]+)\}\//.exec(spec.path)?.[1];
      requireSpec(spec.localItem === true && drive && (slot && ids[slot] === drive || library?.implicit && drive === "driveId") && args[drive] === "driveId" &&
        spec.consumes?.[drive] && !spec.fields.remoteItem && !spec.fields.parentReference);
    }
    for (const [path, key] of Object.entries(spec.matchArgs ?? {})) {
      const parts = path.split(".");
      requireSpec(parts.length <= 6 && parts.every(fieldName) &&
        (Object.values(ids).includes(key) || spec.termSet && key === "groupId" || named && key === "driveItemId" ||
          sharedMailboxHelpers && key === "folderId" || (spec.rootEvidence || library?.implicit) && key === "driveId"));
    }
    if (spec.filter) {
      const { field, op, arg } = spec.filter;
      const parts = field.split("/");
      requireSpec(parts.length <= 6 && parts.every(key => fieldName(key) && key !== "optional" && key !== "nullable") &&
        ["eq", "ge", "le"].includes(op) && Object.hasOwn(args, arg));
      const type = args[arg];
      const output = property(spec.fields, parts);
      requireSpec(op === "eq" || type === "integer" || type === "dateTime");
      requireSpec(type === "integer" ? output === "number" : type === "boolean" ? output === "boolean" :
        output === "string" || output === "id");
      bound.add(arg);
    }
  }
  requireSpec(bound.size === Object.keys(args).length);
  if (spec.paging === "page" && !(spec.method === "GET" ? spec.skipTop || spec.sharedMailboxMember || spec.sharedMember : spec.schedule)) {
    shape.limit = z.int().min(1).max(10).optional();
    types.push("limit?:number");
  }
  return { vocabulary, placement, navigation, ownerFile, photo, planner, binaryHelpers, sharedMailboxHelpers, shared, groupMail, notes, library, window, cells, schema: z.strictObject(shape), params: types.join(",") };
}

// Projection has already validated field names and bounded the depth. Include
// wrapper and array keys in the path so a nested ID cannot pass a top-level check.
function checkIdentifierOutputs(spec: ReadSpec, terminal: boolean) {
  // A join code may only echo its verified, caller-supplied value.
  const joinCode = spec.method === "GET" && spec.op === "meetings.online.find" &&
    spec.args?.joinMeetingId === "id" && !spec.consumes?.joinMeetingId &&
    spec.filter?.field === "joinMeetingIdSettings/joinMeetingId" && spec.filter.arg === "joinMeetingId" &&
    spec.filter.op === "eq";
  function visit(field: unknown, path: string) {
    if (identifier(field)) {
      requireSpec(path === spec.produces?.field || (path === "id" && terminal) ||
        (joinCode && path === "joinMeetingIdSettings/joinMeetingId" && field === "id"));
    } else if (field && typeof field === "object") {
      for (const [key, child] of Object.entries(field)) visit(child, path ? path + "/" + key : key);
    }
  }
  visit(spec.fields, "");
}

// Only trusted, statically reviewed specs enter this compiler. No MCP arguments can supply a descriptor.
export function defineRead(descriptor: ReadSpec) {
  const spec = structuredClone(descriptor);
  validateAvailability(spec);
  const { op, revision, effect, target, scope, version, method, path, operationId, documentation, paging } = spec;
  requireSpec(/^[a-z][\w]*(?:\.[a-zA-Z][\w]*)+$/.test(op) && revision.trim() && effect === "read");
  requireSpec((version === "v1.0" || version === "beta") && (method === "GET" || method === "POST") &&
    (paging === "page" || paging === "single") && operationId.trim() && /^[\w.-]+$/.test(documentation) &&
    /^[a-zA-Z][\w-]*(?:\.[\w-]+)+$/.test(scope));
  const { vocabulary, placement, navigation, ownerFile, photo, planner, schema, params, binaryHelpers, sharedMailboxHelpers, shared, groupMail, notes, library, window, cells } = parameters(spec);
  const mailDelta = spec.method === "GET" && spec.mailDelta;
  if ("mailDelta" in spec || /^mail\.(?:messages|folders|notes)\.delta$/.test(op) ||
      /^\/me\/(?:notes|mailFolders(?:\/[^/]+\/messages)?)\/delta$/i.test(path)) validateMailDelta(spec);
  const outlookDelta = spec.method === "GET" ? spec.outlookDelta : undefined;
  const calendarDelta = outlookDelta === "calendar" || /^calendar\.(?:selfDelta|delta)\./.test(op) ||
    /^\/(?:me|users\/[^/]+)\/(?:calendar\/|(?:calendarGroups\/[^/]+\/)?calendars\/[^/]+\/)?(?:calendarView|events|calendars)\/delta$/i.test(path);
  if (!calendarDelta) validateSelfCalendar(spec);
  const calendarSelect = calendarDelta ? validateCalendarDelta(spec) : undefined;
  if (!calendarDelta && "outlookDelta" in spec || /^people\.(?:contacts|personal)\.(?:folderChanges|changes)$/.test(op) ||
      /\/contactFolders(?:\/[^/]+\/contacts)?\/delta$/i.test(path)) validateContactsDelta(spec);
  const mailDeltaPrefer = outlookDelta || mailDelta && op === "mail.folders.delta" ? "odata.maxpagesize=10" : undefined;
  const deltaSelect = mailDelta ? mailDeltaSelect(op) : outlookDelta === "contacts" ? contactsDeltaSelect(op) : calendarSelect;
  const memberLookup = spec.method === "GET" && (spec.sharedMailboxMember || !!spec.sharedMember);
  const mailAttachmentHelpers = spec.method === "GET" && spec.mailAttachmentParent !== undefined ?
    attachmentHelpers(spec) : undefined;
  const binary = spec.method === "GET" ? spec.binary : undefined;
  const taskContainer = taskContainerPolicy(spec);
  const taskData = spec.method === "GET" ? spec.taskData : undefined;
  if (op === "tasks.planner.requirements" || version === "beta" && operationId === "planner.tasks.GetDetails") {
    requireSpec(taskData === "requirements");
  }
  if (op === "tasks.todo.listDelta" || path === "/me/todo/lists/delta") requireSpec(taskData === "listDelta");
  const taskDeltaPrefer = taskData === "listDelta" ? "odata.maxpagesize=10" : undefined;
  if (taskData !== undefined) {
    requireSpec(spec.method === "GET" && spec.skipSelect && !binary && !spec.filter &&
      (!isTaskDelta(taskData) || spec.skipTop));
    validateTaskData(spec);
  }
  requireSpec(schema.safeParse(spec.example).success);
  if (window) calendarWindow(spec.example, window === "utc");
  if (spec.method === "POST" && spec.schedule) scheduleQuery(spec.example);
  if (spec.method === "POST" && spec.meetingTimes) meetingQuery(spec.example);
  const ownerRoles = ownerFile?.action === "roles" || ownerFile?.action === "permission";
  const sharing = ownerRoles ? undefined : sharingPolicy(spec);
  const profileSummary = profileSummaryPolicy(spec);
  const shifts = shiftsPolicy(spec);
  const fields = projection(spec.fields, binary ? 16_000 : 4096, !!cells);
  const single = paging === "single";
  const last = single && method === "GET" && /\{([\w-]+|id\|name)\}$/.exec(path)?.[1];
  const nameKey = last === "name" && spec.workbook && spec.ids?.name;
  const itemKey = last && !nameKey && spec.ids?.[last];
  if (itemKey) requireSpec(spec.fields.id === spec.args?.[itemKey] ||
    (spec.fields.id === "id" && spec.args?.[itemKey] === "guid"));
  const termSet = spec.method === "GET" && spec.termSet;
  const keys = vocabulary ? vocabulary.keys.filter(k => vocabulary.action !== "children" || k !== "termId") : [...new Set(Object.values(spec.ids ?? {}))].filter(key => !(shared?.knownFolder && key === "knownFolder"));
  if (navigation?.position) keys.push(...Object.values(navigation.position));
  if (planner) keys.push(planner.key);
  if (binary === "noteLocationResource") keys.push("pageId");
  if (binary === "noteResource") keys.push("notebookId", "sectionId", "pageId");
  if (library?.root) keys.unshift(library.implicit ? "driveId" : library.key);
  // Unlike site taxonomy, the general store keeps its named group as an
  // explicit parent even after that selector drops out of the wire route.
  if (target === "termStore" && spec.consumes?.groupId && !keys.includes("groupId")) keys.unshift("groupId");
  if (shared?.calendarId) keys.push("calendarId");
  const workbook = spec.workbook;
  const root = spec.method === "GET" && spec.rootEvidence;
  if (workbook && target === "me" || root || ownerFile?.implicit) keys.unshift("driveId");
  if (ownerFile?.implicit && spec.consumes?.rootId) keys.push("rootId");
  if (sharedMailboxHelpers && spec.consumes?.folderId) keys.push("folderId");
  const { produces, consumes } = spec;
  if (produces?.kind === "excel.task") requireSpec(spec.workbook && op === "excel.worksheet.tasks.list" && version === "beta");
  if (produces?.kind === "excel.comment") requireSpec(spec.workbook && op === "excel.comments.list");
  if (produces?.as !== undefined || produces?.kind === "excel.name" || produces?.kind === "excel.chart") {
    validateNameProducer(spec);
  }
  // The reader either seals the returned ID or restores the verified input
  // reference for an exact item. A raw provider ID has no place in the result.
  const terminal = !!(itemKey && consumes?.[itemKey]);
  if (Object.hasOwn(spec.fields, "id")) requireSpec(produces?.field === "id" || terminal);
  checkIdentifierOutputs(spec, terminal);
  const shape = { ...schema.shape };
  const example = { ...spec.example };
  if (produces) {
    requireSpec(produces.kind && (produces.as || identifier(spec.fields[produces.field])) && keys.length <= 4);
    Object.freeze(produces);
  }
  if (consumes) {
    // Only path selectors parent the new set reference. The group's issuer
    // remains in the transitive proof even though children use site + set.
    validateConsumers(consumes, vocabulary?.keys ?? (placement ? [...keys, "partId"] : termSet ? [...keys, "groupId"] : op === namedRoot ? [...keys, "driveItemId"] : keys),
      vocabulary ? { vocabulary: spec.op } : spec.op === "teams.replyHostedItem" || spec.op === "sharepoint.pages.columnPartAtIndex" ||
        spec.op === "sharepoint.pages.columnPositionAtIndex" ? spec.op : undefined);
    for (const [key, rule] of Object.entries(consumes)) {
      shape[key] = z.string().regex(referencePattern).describe("Reference from " + rule.from.join(" or "));
      example[key] = referenceExample;
      Object.freeze(rule.from);
      Object.freeze(rule.parents);
      Object.freeze(rule);
    }
    Object.freeze(consumes);
  }
  const external = consumes ? z.strictObject(shape) : schema;
  // Drive item IDs are unique within their drive, even when the listing is nested.
  // Verify the listing's immediate folder on receipt and bind the ID to its drive.
  // Child terms may be looked up by ID in their original set. Their
  // issuing read remains in the proof. Never infer a parent from this ID.
  let container: string | undefined = op === "sharepoint.terms.children" || op === branch ? "termId" : undefined;
  if (spec.method === "GET" && spec.localItem && produces &&
    path === "/drives/{drive-id}/items/{driveItem-id}/children") {
    const folder = spec.ids?.["driveItem-id"];
    container = folder;
    requireSpec(folder && spec.matchArgs?.["parentReference.id"] === folder && spec.consumes?.[folder] &&
      spec.args?.[folder] === "driveItemId" && produces.field === "id" && spec.fields.id === "driveItemId");
  }
  const references = produces || consumes ? Object.freeze({
    rootEvidence: root,
    ownDrive: spec.method === "GET" && spec.ownDrive,
    fileEvidence: spec.method === "GET" && spec.fileEvidence,
    workbookEvidence: spec.method === "GET" && spec.workbookEvidence,
    produces, consumes, itemKey, parents: Object.freeze(keys.filter(key => key !== itemKey && key !== container)),
    parse(value: unknown) {
      const result = external.safeParse(value);
      if (!result.success) throw new GraphError("invalid_arguments");
      return result.data;
    },
  }) : undefined;
  const checks = Object.entries(spec.method === "GET" ? spec.matchArgs ?? {} : {});
  const instance = spec.method === "GET" && spec.matchArgs?.seriesMasterId === "eventId";
  const select = new Set(profileSummary ? [profileSummary.select] : (library?.history?.delta ? library.select : undefined) ?? ownerFile?.select ?? sharing?.select ?? deltaSelect ?? (root ? rootChecks : fields.select.split(",")));
  if (op === "tasks.planner.self.rosterPlans") {
    select.delete("rosterId");
    select.add("container");
  }
  for (const [name] of checks) select.add(name.split(".")[0] ?? "");
  const calendarOwner = ownedCalendarItem(spec);
  const calendarAttachment = spec.method === "GET" && spec.documentation === "event-list-attachments";
  if (calendarOwner || spec.method === "GET" && spec.calendarShared !== undefined) for (const key of calendarChecks) select.add(key);
  const expandParent = spec.method === "GET" ? (termSet ? "parentGroup" : spec.expandParent) : undefined;
  if (expandParent) select.delete(expandParent);
  const groupEvidence = generalGroupEvidence(op);
  if (groupEvidence?.select) select.add(groupEvidence.select);
  if (vocabulary?.select) select.add(vocabulary.select);
  for (const key of notes?.expand ?? []) select.delete(key);
  if (notes && !notes.recent && !notes.expand.length) select.add("userRole");
  if (navigation?.expand || spec.method === "GET" && spec.listTitle) select.delete("fields");
  if (spec.method === "GET" && spec.tenantSite) select.add("sharepointIds");
  if (spec.method === "GET" && (spec.ownNotebook || spec.sharedNotebook)) select.add("userRole");
  if (spec.method === "GET" && spec.sharedNotebook) select.add("isShared");
  if (spec.method === "GET" && spec.customContactFolder) select.add("wellKnownName");
  if (spec.method === "GET" && spec.ownDrive) {
    select.add("owner");
    select.add("driveType");
  }
  if (spec.method === "GET" && spec.localItem) select.add("remoteItem");
  for (const field of library?.select ?? []) select.add(field);
  if (op === libraryItem) select.add("deleted");
  if (spec.method === "GET" && spec.workbookEvidence) for (const key of workbookFields) select.add(key);
  if (spec.method === "GET" && spec.fileEvidence) for (const key of op === namedRoot ? rootChecks : fileChecks) select.add(key);
  if (memberLookup) for (const field of memberFields) select.add(field);
  if (spec.method === "GET" && spec.sharedMember) select.add("accountEnabled");
  for (const field of shared?.adapter.select ?? []) select.add(field);
  for (const field of groupMail?.select ?? []) select.add(field);
  const continuation = !single && method === "GET" && !workbook && !memberLookup;
  const cursors = continuation ? ",cursor?:string" + (mailDelta || outlookDelta || ownerFile?.action === "delta" || library?.history?.delta || isTaskDelta(taskData) ? ",deltaCursor?:string" : "") : "";
  const itemType = produces?.as ? fields.type.slice(0, -1) + "," + produces.as + ":string}" : fields.type;
  const result = `{items:${itemType}[],complete:boolean${cursors}}`;
  const operation: Operation & { terms: string; example: Record<string, unknown> } = {
    op, right: op, effect, topic: spec.topic, source: spec.source, label: spec.label, terms: spec.terms,
    example, args: z.toJSONSchema(external), result, signature: `${op}(${params}) -> ${result}`,
    js: `"${op}"(args:{${params}}${continuation ? ",cursor?:string" : ""}):Promise<${result}>`,
  };
  const transport = {
    id: op, version, method, path, operationId, documentation, scope, target, effect, authority: op,
    projection: JSON.stringify(spec.fields), paging,
    ...(spec.method === "POST" && { sideEffectFree: spec.sideEffectFree }),
    preconditions: JSON.stringify({ args: spec.args, ids: spec.ids, produces, consumes,
      ...(spec.method === "GET" ? { filter: spec.filter, skipSelect: spec.skipSelect,
        sharedMailboxMember: spec.sharedMailboxMember, sharedMailbox: spec.sharedMailbox, sharedMailboxHelpers,
        mailDelta: spec.mailDelta, mailDeltaSelect: mailDelta ? deltaSelect : undefined, mailDeltaPrefer,
        calendarOwner: calendarOwner ? ownerChecks : undefined, calendarAttachmentLabel: calendarAttachment ? attachmentLabelPolicy : undefined,
        ownCalendar: spec.ownCalendar, calendarDeltaContentType: calendarDelta ? "application/json" : undefined,
        outlookDelta, outlookDeltaSelect: outlookDelta ? deltaSelect : undefined, outlookDeltaMarker: outlookDelta && "series-v1",
        mailDeltaMarker: mailDelta ? "series-v1" : undefined,
        ownerFile, sharingSelect: sharing?.select, sharingHelper: sharing?.helper,
        library: spec.library, libraryHistory: library?.history, librarySelect: library?.select, libraryHelpers: library?.membership?.helpers,
        noteLocation: notes && { query: notes.query, expand: notes.expand, recent: notes.recent, helpers: notes.helpers },
        groupMail: spec.groupMail, groupMailHelpers: groupMail?.helpers, groupMailSelect: groupMail?.select,
        sharedMember: spec.sharedMember, sharedResource: spec.sharedResource, sharedSelect: shared?.adapter.select, sharedHelpers: shared?.helpers,
        shifts, sectionType: op === "teams.sections" || op === "teams.section" ? "userDefined" : undefined,
        taskSelf: spec.taskSelf, ownPlanner: spec.ownPlanner, ownPeople: spec.ownPeople,
        profileSummary, profileContentType: profileContentType(op),
        photoSizes: photo && "size" in photo.args ? photoSize.options : undefined, teamsText: spec.teamsText, teamsUser: spec.teamsUser, teamsSelf: spec.teamsSelf,
        binary, binaryHelpers, mailAttachmentHelpers, taskContainer, taskData, taskDeltaPrefer, planner,
        deltaExpand: taskData === "delta" || taskData === "planTaskDelta" ? "details" : undefined, calendarWindowDays: spec.calendarWindow && windowDays, calendarShared: spec.calendarShared,
        workbookHelpers: workbook && target === "drives" ? driveHelpers(operationId, op) :
          workbook ? workbookHelpers(operationId, op, version) : undefined,
        siteSearch: spec.siteSearch, listTitle: spec.listTitle, navigation, placement, vocabulary,
        expandParent, groupEvidence, tenantSite: spec.tenantSite, termSet: spec.termSet, ownNotebook: spec.ownNotebook,
        customContactFolder: spec.customContactFolder, sharedNotebook: spec.sharedNotebook,
        rootEvidence: spec.rootEvidence, ownDrive: spec.ownDrive, driveSearch: spec.driveSearch, fileEvidence: spec.fileEvidence, workbookEvidence: spec.workbookEvidence, localItem: spec.localItem, channelToken: spec.channelToken,
        skipTop: spec.skipTop, pagingKey: spec.pagingKey, matchArgs: spec.matchArgs } : { body: spec.body,
        workbookHelpers: workbook && target === "drives" ? driveHelpers(operationId, op) :
          workbook ? workbookHelpers(operationId, op, version) : undefined,
        ownAvailability: spec.ownAvailability, meetingTimes: spec.meetingTimes && meetingPolicy,
        schedule: spec.schedule && schedulePolicy }) }),
  };
  const limits = createHash("sha256").update(JSON.stringify(transport)).digest("base64url");
  const right = Object.freeze({
    ...(consumes && { requiresAny: Object.freeze(Object.values(consumes).map(rule => rule.from)) }),
    id: op, revision, effect, label: spec.label.en, description: spec.description, scopes: Object.freeze([scope]), limits,
  });

  function plan(value: unknown, identity?: { oid?: string; tid?: string }) {
    if (!object(value)) throw new GraphError("invalid_arguments");
    const parsed = schema.safeParse(value);
    if (!parsed.success) throw new GraphError("invalid_arguments");
    const args = parsed.data;
    if (window) calendarWindow(args, window === "utc");
    // A resource ID is derived privately from the selected page's returned HTML.
    const locationPath = binary === "noteLocationResource" ?
      path.replace("resources/{onenoteResource-id}/content", "pages/{onenotePage-id}/content") : path;
    let resolved = binary === "noteResource" ? "/me/onenote/pages/" + encodeURIComponent(String(args.pageId)) :
      locationPath.replace(/\{([\w-]+|id\|name)\}/g, (_, slot: string) => {
      if ((spec.method === "GET" ? ownerFile?.self || spec.taskSelf || spec.ownPlanner || spec.teamsSelf || spec.ownPeople || spec.ownCalendar : spec.ownAvailability) && slot === "user-id") {
        memberAccount(identity);
        return String(identity?.oid);
      }
      if (placement && slot === "webpart-index") return placementIndex(placement, args);
      if (photo && slot === "profilePhoto-id") return photoSize.parse(args.size);
      if (window === "utc" && (slot === "StartDateTime" || slot === "EndDateTime")) {
        return reminderLiteral(args[slot === "StartDateTime" ? "startDateTime" : "endDateTime"]);
      }
      if (window === "utc" && (slot === "startDateTime" || slot === "endDateTime")) {
        return op === "calendar.personal.reminders" ? reminderLiteral(args[slot]) : String(args[slot]);
      }
      if ((op === namedRoot || ownerFile?.action === "byName" || library?.history?.lookup === "byName") && slot === "item-path") return namedSegment(args.name);
      if (spec.method === "GET" && (spec.driveSearch || ownerFile?.action === "search" || library?.history?.lookup === "search") && slot === "q") return driveLiteral(args.q);
      if (spec.workbook && slot === "address" && typeof args.address === "string") return args.address;
      if (notes?.recent && slot === "includePersonalNotebooks") return String(args[slot]);
      const key = binary === "noteLocationResource" && slot === "onenotePage-id" ? "pageId" : spec.ids?.[slot];
      const segment = key && args[key];
      if (typeof segment !== "string") throw new GraphError("invalid_arguments");
      return encodeURIComponent(segment);
    });
    if (op === "teams.myChannelAccess") {
      memberAccount(identity);
      // The documented userId-only overload defaults to the caller's tenant.
      resolved = resolved.replace(accessSegment, "doesUserHaveAccess(userId='" + identity?.oid + "')");
    }
    if ((op === "sharepoint.terms.groups" || vocabulary?.action === "groups") && (typeof args.name !== "string" || args.name.trim() !== args.name)) {
      throw new GraphError("invalid_arguments");
    }
    const url = new URL(`https://graph.microsoft.com/${version}${resolved}`);
    const skipTop = spec.method === "GET" && spec.skipTop;
    const suggestions = spec.method === "POST" && spec.meetingTimes ? meetingQuery(args) : undefined;
    const scheduled = spec.method === "POST" && spec.schedule ? scheduleQuery(args) : undefined;
    if (memberLookup || shifts) memberAccount(identity);
    const size = memberLookup ? 2 : scheduled?.size ?? (skipTop ? 10 : typeof args.limit === "number" ? args.limit : 5);
    let body: string | undefined;
    if (spec.method === "GET") {
      if (window === "query") {
        for (const key of ["startDateTime", "endDateTime"]) url.searchParams.set(key, String(args[key]));
      }
      if (spec.siteSearch) url.searchParams.set("search", String(args.query));
      if (planner) url.searchParams.set("$filter", plannerPredicate(planner, args));
      if (!spec.skipSelect && !binary) url.searchParams.set("$select", [...select].join(","));
      if (!single && !skipTop) url.searchParams.set("$top", String(size));
      if (profileSummary) url.searchParams.set("$expand", profileSummary.expand);
      if (expandParent) url.searchParams.set("$expand", vocabulary?.expand ?? groupEvidence?.expand ?? expandParent);
      if (notes?.query) url.searchParams.set("$expand", notes.query);
      if (navigation) siteNavigationQuery(navigation, url, args);
      if (spec.listTitle) url.searchParams.set("$expand", "fields(select=Title)");
      if (spec.sharedNotebook && !single) url.searchParams.set("$filter", "userRole eq 'Reader' or userRole eq 'Contributor'");
      if (spec.ownNotebook && !single) url.searchParams.set("$filter", "userRole eq 'Owner'");
      if (spec.filter) {
        const { field, op, arg } = spec.filter;
        url.searchParams.set("$filter", `${field} ${op} ${literal(args[arg], spec.args?.[arg])}`);
      }
      url.search = url.search.replaceAll("+", "%20");
    } else {
      body = scheduled?.body ?? suggestions?.body ?? JSON.stringify(Object.fromEntries(Object.entries(spec.body).map(([name, key]) => [name, args[key]])));
      if (new TextEncoder().encode(body).length > 16_384) throw new GraphError("too_large");
    }
    const sharedCalendar = spec.method === "GET" ? spec.calendarShared : undefined;
    function constrain(rows: unknown[]) {
      if (scheduled) return scheduled.order(rows);
      if (shifts && !single) return rows.filter(row => scheduleRow(shifts, row, args.teamId, identity, false));
      if (op === "teams.sections") return rows.filter(customSection);
      if (spec.documentation === "user-list-manager" || spec.documentation === "user-list-directreports") {
        return reportingUsers(rows, args.userId ?? identity?.oid, single);
      }
      if (memberLookup && rows.length > 1) throw new GraphError("provider_error");
      if (spec.method === "GET" && spec.customContactFolder && !single) return rows.filter(row => {
        const role = property(row, ["wellKnownName"]);
        if (role !== null && typeof role !== "string") throw new GraphError("provider_error");
        return role === null;
      });
      if (sharedCalendar !== undefined) return rows.filter(row => namedCalendar(row, sharedCalendar));
      return rows;
    }
    function project(row: unknown, series?: string) {
      if (calendarOwner) checkCalendarOwner(row);
      if (suggestions) return fields.project(suggestions.project(row));
      if (outlookDelta) {
        if (!series) throw new GraphError("invalid_cursor");
        return fields.project(outlookDelta === "calendar" ? calendarDeltaRow(op, row, series) : contactsDeltaRow(op, row, args, series));
      }
      if (mailDelta) {
        if (!series) throw new GraphError("invalid_cursor");
        return fields.project(mailDeltaRow(op, row, args, series));
      }
      if (notes && !binary) verifyNoteLocation(row, notes);
      if (target === "termStore") checkGeneralTerm(op, row, args);
      if (vocabulary) checkVocabulary(vocabulary, row, args);
      if (placement) row = placementRow(placement, args, row);
      if (navigation) row = siteNavigationRow(navigation, row);
      if (target === "sites") checkSiteBranch(op, row, args.termId);
      if (library?.history?.delta) return fields.project(driveDeltaRow(row, args, series, "documentLibrary"));
      if (ownerFile?.action === "delta") return fields.project(driveDeltaRow(row, args, series));
      if (ownerFile && !binary) row = ownerRow(ownerFile, row, args, identity);
      if (op === "sharepoint.pages.part") row = pagePart(row, args.partId);
      if (spec.method === "GET" && spec.ownDrive) {
        const owner = property(row, ["owner", "user", "id"]);
        const type = property(row, ["driveType"]);
        if (typeof owner !== "string" || !owner || owner.toLowerCase() !== identity?.oid?.toLowerCase() ||
          (type !== "personal" && type !== "business")) throw new GraphError("provider_error");
      }
      if (root && (!identity?.tid || typeof args.driveId !== "string" || !rootEvidence(row, identity.tid, args.driveId))) {
        throw new GraphError("provider_error");
      }
      if (op === namedRoot && !exactRootName(row, args.name)) throw new GraphError("provider_error");
      if (spec.method === "GET" && spec.driveSearch) checkDriveHit(row);
      if (op === libraryItem) checkLibrarySite(row, args.siteId, identity?.tid);
      if (spec.method === "GET" && spec.localItem && property(row, ["remoteItem"]) != null) {
        throw new GraphError("provider_error");
      }
      for (const [name, key] of checks) {
        if (property(row, name.split(".")) !== args[key]) throw new GraphError("provider_error");
      }
      if (profileSummary) checkProfileSummary(row, profileSummary);
      if (!binary && (photo || (scope === "Contacts.Read" && documentation === "profilephoto-get"))) {
        checkPhoto(row, args.size, args.folderId);
      }
      if (planner) checkPlannerParent(planner, row, args);
      if (instance && (property(row, ["id"]) === args.eventId ||
          !["occurrence", "exception"].includes(String(property(row, ["type"]))))) throw new GraphError("provider_error");
      if (taskContainer) checkTaskContainer(taskContainer, row, args);
      if (op === "tasks.planner.self.rosterPlans") {
        row = { title: property(row, ["title"]), createdDateTime: property(row, ["createdDateTime"]),
          rosterId: property(row, ["container", "containerId"]) };
      }
      if (spec.method === "GET" && spec.customContactFolder && property(row, ["wellKnownName"]) !== null) {
        throw new GraphError("provider_error");
      }
      if (spec.method === "GET" && spec.sharedNotebook) {
        const role = property(row, ["userRole"]);
        if (property(row, ["isShared"]) !== true || (role !== "Reader" && role !== "Contributor")) {
          throw new GraphError("provider_error");
        }
      }
      if (spec.method === "GET" && spec.ownNotebook && property(row, ["userRole"]) !== "Owner") {
        throw new GraphError("provider_error");
      }
      if (memberLookup) {
        if (spec.sharedMember && property(row, ["accountEnabled"]) !== true) throw new GraphError("provider_error");
        memberDigest(row, identity);
      }
      if (cells) checkCells(cells, row, args.address);
      if (spec.documentation === "chatmessage-list-hostedcontents" || spec.documentation === "chatmessagehostedcontent-get") checkHostedType(row);
      if (spec.method === "GET" && spec.teamsUser) tenantParticipant(row, identity?.tid);
      if (shifts && !scheduleRow(shifts, row, args.teamId, identity, single)) throw new GraphError("provider_error");
      if (spec.source === "Teams") checkTeamsView(row, op, identity?.tid);
      if (ownerRoles || library?.history?.roles) sharingRow(row, false);
      const item = fields.project(sharing ? sharingRow(row, sharing.status) : taskData ? taskRow(taskData, row, identity?.oid) :
        spec.method === "GET" && spec.teamsText ? teamsMessage(row, op) : row);
      if (calendarAttachment) projectCalendarAttachment(item);
      if (op === "mail.shared.preview") checkInboxPreview(item);
      if (spec.method === "GET" && op.startsWith("tasks.todo.")) projectTodoMetadata(op, item);
      if (spec.method === "GET" && spec.tenantSite) {
        const ids = property(row, ["sharepointIds"]);
        const [, site, web] = String(item.id).toLowerCase().split(",");
        if (!object(ids) || typeof ids.siteId !== "string" || ids.siteId.toLowerCase() !== site ||
          typeof ids.webId !== "string" || ids.webId.toLowerCase() !== web ||
          typeof ids.tenantId !== "string" || !identifiers.guid.safeParse(ids.tenantId).success ||
          ids.tenantId.toLowerCase() !== identity?.tid?.toLowerCase()) throw new GraphError("provider_error");
      }
      if (workbook && version === "beta") {
        for (const [value, max] of [[item.priority, 10], [item.percentComplete, 100]] as const) {
          if (value !== null && (typeof value !== "number" || !Number.isInteger(value) || value < 0 || value > max)) {
            throw new GraphError("provider_error");
          }
        }
      }
      if (workbook && version === "v1.0" && op.startsWith("excel.comment") && item.contentType !== "plain") throw new GraphError("provider_error");
      if (nameKey && (item.name !== args[nameKey] || nameKey === "nameRef" && item.scope !== "Workbook")) {
        throw new GraphError("provider_error");
      }
      if (produces?.as && (!workbookName.safeParse(item.name).success ||
          (produces.as === "nameRef" && item.scope !== "Workbook"))) throw new GraphError("provider_error");
      if (itemKey && item.id !== args[itemKey]) throw new GraphError("provider_error");
      if (spec.method === "GET" && spec.filter) {
        const { field, arg, op } = spec.filter;
        if (!matches(property(item, field.split("/")), args[arg], spec.args?.[arg], op)) throw new GraphError("provider_error");
      }
      return item;
    }
    const pagingKey = spec.method === "GET" && spec.channelToken ? "channel" :
      spec.method === "GET" ? spec.pagingKey ?? "graph" : "graph";
    const verifyParent = mailAttachmentHelpers ? attachmentParent(args) : undefined;
    const verifyMember = sharedMailboxHelpers || shared ? mailboxProbe(args.userId, identity, shared?.lookup) : undefined;
    const resource = placement ? placementBoundary(placement, args, url) : shared ? { args, adapter: shared.adapter, authority: shared.parent, peer: true as const } :
      sharing?.helper ? { args: { ...args, tenant: identity?.tid, subject: identity?.oid },
        adapter: sharingProbe, authority: sharingProbe.authority, peer: false as const } :
      library?.membership ? { args: { ...args, tenant: identity?.tid?.toLowerCase() }, adapter: library.membership,
        authority: library.authority, peer: false as const } :
      notes?.boundary ? { ...notes.boundary, args: { ...args, tenant: identity?.tid }, peer: false as const } :
      groupMail && { args, adapter: groupMail, authority: "mail.groups.memberships", peer: false as const };
    const verifyVocabulary = vocabulary && vocabularyProbe(vocabulary, args, identity?.tid);
    return { url, method, body, single, size, project, constrain, verifyVocabulary, skipTop, pagingKey, workbook, binary, taskData,
      verifyParent, verifyMember, memberLookup, resource, library, ownerFile, sharing, mailDelta, mailDeltaPrefer: mailDeltaPrefer ?? taskDeltaPrefer, outlookDelta };
  }

  const contract = Object.freeze({ operation: Object.freeze(operation), right, transport: Object.freeze(transport), plan, references });
  contracts.add(contract);
  return contract;
}

export type ReadContract = ReturnType<typeof defineRead>;
const contracts = new WeakSet<object>();

export function isReadContract(value: unknown): value is ReadContract {
  return object(value) && contracts.has(value);
}
