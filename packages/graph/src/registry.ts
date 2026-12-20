import { metricReads, roleReads, selectorReads } from "./reads/file-selectors.ts";
import { heldVocabularies } from "./reads/site-vocabulary.ts";
import type { ChangeContract } from "./change.ts";
import { changes as calendarChanges, reminderChanges } from "./changes/calendar.ts";
import { homeChanges } from "./changes/documents.ts";
import { createRootWorkbook } from "./changes/documents-xlsx.ts";
import { changes as workbookChanges } from "./changes/excel.ts";
import { copy, draftActions, reviewedActions } from "./changes/mail-actions.ts";
import { filingChanges } from "./changes/mail-filing.ts";
import { changes as mailChanges, disableRule } from "./changes/mail.ts";
import { changes as meetingChanges } from "./changes/meetings.ts";
import { changes as noteChanges } from "./changes/onenote.ts";
import { changes as peopleChanges } from "./changes/people.ts";
import { changes as siteChanges } from "./changes/sharepoint.ts";
import { plannerChanges } from "./changes/planner.ts";
import { changes as taskChanges } from "./changes/tasks.ts";
import { changes as teamChanges, unreadAfter } from "./changes/teams.ts";
import { defineRead, type ReadContract } from "./contracts.ts";
import { availabilityReads } from "./reads/calendar-availability.ts";
import { groupCalendarReads } from "./reads/calendar-group.ts";
import { selfCalendarReads } from "./reads/calendar-self.ts";
import { calendarDeltaReads } from "./reads/calendar-delta.ts";
import { calendarMemberLookup, pendingSharedCalendarReads, sharedCalendarReads } from "./reads/calendar-shared.ts";
import { reads as calendar, pendingCalendarReads } from "./reads/calendar.ts";
import { reads as excel, booleanCalculations, dateCalculations, textCalculations } from "./reads/excel.ts";
import { generalTermReads } from "./reads/general-terms.ts";
import { ownerReads } from "./reads/file-owner.ts";
import { defaultItemReads, libraryHistoryReads, locationReads, navigationReads } from "./reads/file-locations.ts";
import { sharingReads } from "./reads/file-sharing.ts";
import { reads as files, driveRootGet, rootByName, officeReads, textDownload } from "./reads/files.ts";
import { mailDeltaReads } from "./reads/mail-delta.ts";
import { groupDirectoryReads, groupMailReads, groupMembership } from "./reads/mail-groups.ts";
import { mailPreviewReads, memberLookup, sharedInboxReads } from "./reads/mail-shared.ts";
import { folderAttachmentDetail, reads as mail } from "./reads/mail.ts";
import { eventReadContracts, reads as meetings } from "./reads/meetings.ts";
import { locationReads as noteLocations, locationMediaReads } from "./reads/onenote-locations.ts";
import { reads as onenote, resourceReads } from "./reads/onenote.ts";
import { facetReads, profileSummaries } from "./reads/people-facets.ts";
import { photoReads } from "./reads/people-photo.ts";
import { personalPeopleReads } from "./reads/people-personal.ts";
import { profileReads, profileSelectors, profileVisibility } from "./reads/people-profile.ts";
import { memberLookup as peopleMemberLookup, sharedPeopleReads } from "./reads/people-shared.ts";
import { contactDetails, reads as people } from "./reads/people.ts";
import { heldSiteNavigation, heldPagePlacements } from "./reads/site-navigation.ts";
import { reads as sharepoint, heldBranchReads, pendingSiteReads } from "./reads/sharepoint.ts";
import { boardReads } from "./reads/planner-board.ts";
import { attachmentText, heldTaskReads, membershipPlans, plannerRequirements, personalActivity, reads as tasks } from "./reads/tasks.ts";
import { scheduleReads } from "./reads/teams-schedule.ts";
import { reads as teams, pendingTeamsReads, heldTeamsReads, familyTeamsReads, channelRosterReads } from "./reads/teams.ts";
import { driveWorkbookSpecs } from "./workbook-drive.ts";

const driveWorkbooks = driveWorkbookSpecs().map(spec => defineRead(spec));
const typedCalculations = [...booleanCalculations, ...dateCalculations, ...textCalculations];
const membershipChecks = new Set(["teams.associatedTeams", "teams.myChatMembers", "teams.myChannelAccess"]);
const pendingSelectors = new Set([
  "calendar.mailbox.view", "calendar.mailbox.reminders", "calendar.self.reminders",
  "calendar.self.permissions", "calendar.self.permission", "calendar.self.eventPermissions", "calendar.self.eventPermission",
  "people.contacts.childCompanies", "people.contacts.childCategories"]);
const pendingReads: readonly ReadContract[] = [
  ...selectorReads, ...roleReads, ...metricReads,
  ...mailPreviewReads, folderAttachmentDetail,
  ...heldSiteNavigation, ...heldPagePlacements, ...heldVocabularies,
  ...heldTeamsReads.filter(read => !membershipChecks.has(read.right.id)),
  ...channelRosterReads, ...scheduleReads, ...defaultItemReads, ...libraryHistoryReads,
  ...locationMediaReads, ...boardReads,
  ...groupCalendarReads, ...availabilityReads,
  ...profileSummaries, ...facetReads,
  ...personalPeopleReads.filter(read => pendingSelectors.has(read.right.id)),
  ...selfCalendarReads.filter(read => pendingSelectors.has(read.right.id)),
];
const directReads: readonly ReadContract[] = [
  ...ownerReads,
  ...photoReads, ...personalPeopleReads.filter(read => !pendingSelectors.has(read.right.id)),
  ...familyTeamsReads,
  ...heldTaskReads,
  ...calendarDeltaReads, ...selfCalendarReads.filter(read => !pendingSelectors.has(read.right.id)),
];

// Redirect targets need separate proof. New Teams scopes need a distinct
// tenant consent review before they become candidates.
const awaitingProof = directReads.filter(({ right }) =>
  right.id === "files.owner.me.textDownload" || right.id === "files.owner.users.textDownload" ||
  right.scopes.includes("TeamworkSection.Read") || right.scopes.includes("UserTeamwork.Read"));

// Eligible for separate consent and review in the application release snapshot.
const candidates: readonly ReadContract[] = [
  ...pendingCalendarReads, ...resourceReads, ...pendingSiteReads, ...pendingTeamsReads, ...locationReads, ...navigationReads, ...driveWorkbooks,
  personalActivity, membershipPlans,
  groupMembership, ...groupMailReads,
  calendarMemberLookup, ...sharedCalendarReads, ...pendingSharedCalendarReads, peopleMemberLookup, ...sharedPeopleReads,
  ...profileReads,
  ...groupDirectoryReads, ...mailDeltaReads, ...profileSelectors, ...profileVisibility, ...contactDetails,
  ...typedCalculations,
  ...noteLocations, ...generalTermReads, ...heldBranchReads, ...heldTeamsReads.filter(read => membershipChecks.has(read.right.id)),
  attachmentText, plannerRequirements, ...sharingReads,
];

// Explicit catalog evidence only. Runtime grants are selected independently.
export const evidenceReads: readonly ReadContract[] = Object.freeze([
  ...calendar, ...excel, ...files, driveRootGet, rootByName, ...officeReads, ...mail, memberLookup, ...sharedInboxReads,
  ...meetings, ...eventReadContracts, ...onenote, ...people, ...sharepoint, ...tasks, ...teams, ...candidates, ...pendingReads, ...directReads,
]);

// The app independently selects from the approved candidates.
export const extraReads = Object.freeze(evidenceReads.filter(read =>
  read !== textDownload && !pendingReads.includes(read) && !awaitingProof.includes(read)));
export const extraChanges: readonly ChangeContract[] = Object.freeze([
  ...calendarChanges, ...mailChanges, disableRule, ...reviewedActions, ...noteChanges, ...peopleChanges, ...siteChanges, ...taskChanges, ...teamChanges,
  ...homeChanges, ...workbookChanges, ...draftActions,
]);

// Additional contracts here are for source verification only.
export const evidenceChanges: readonly ChangeContract[] = Object.freeze([
  ...plannerChanges,
  ...filingChanges,
  ...extraChanges, unreadAfter, createRootWorkbook, copy, ...reminderChanges, ...meetingChanges,
]);
