import assert from "node:assert/strict";
import { calendarMemberLookup } from "../../../packages/graph/src/reads/calendar-shared.ts";
import { memberLookup as peopleMemberLookup } from "../../../packages/graph/src/reads/people-shared.ts";
import { memberLookup } from "../../../packages/graph/src/reads/mail-shared.ts";
import { reads } from "../../../packages/graph/src/reads/people.ts";
import type { Resolution } from "../resolution.ts";
import type { Area, Evidence, Family, Rule, Source } from "../families.ts";

import { groupDirectoryProofs, groupMailProofs } from "./group-mail.proofs.ts";
import { assertGovernanceReferences } from "./cross-workload.governance.ts";
import { administration, assertAdministrativeSources } from "./cross-workload.metadata.ts";
import { disposition, assertEvidence as assertResources } from "./cross-workload.evidence.ts";
export function assertEvidence(input: Evidence) {
  assertResources(input);
  assertAdministrativeSources(input.sources);
  assertGovernanceReferences(input);
}

const names = (words: string) => new Set(words.trim().split(/\s+/));

// Review by navigation property, retaining the source selector and the complete hierarchy.
// These are not URL rewrites. In particular, no /users or /groups path becomes /me.
function route(row: Source) {
  const path = row.path?.replace(/\/$/, "") ?? "";
  const parts = path.slice(1).split("/").map(s => s.split("(")[0] ?? "");
  const root = parts[0] ?? "";
  const identified = (root === "users" || root === "groups") &&
    (/^\{[^/]*\}$|^[\da-f]{8}-(?:[\da-f]{4}-){3}[\da-f]{12}$/i.test(parts[1] ?? "") || path.startsWith("/" + root + "("));
  const target = root === "me" ? "signed-in user" :
    root === "users" ? identified ? "specified user" : "user directory" :
    root === "groups" ? identified ? "specified group" : "group directory" : root;
  const navigation = parts.slice(1).filter(p => p && !p.startsWith("{") && !/^[\da-f-]{36}$/i.test(p));
  return { root, target, navigation, leaf: navigation.at(-1) ?? root };
}

const posts: [string, Set<string>][] = [
  ["read", names(`checkGrantedPermissionsForApp checkMemberGroups checkMemberObjects getAvailableExtensionProperties
    getByIds getMemberGroups getMemberObjects getUserOwnedObjects getStaffAvailability getArtifacts lookup
    evaluateDynamicMembership validateProperties compute computeRightsAndInheritance discoverAvailableRepositories
    evaluate evaluateApplication evaluateRemoval evaluateClassificationResults extractLabel extractContentLabel runHuntingQuery`)],
  ["membership", names("members addGroup removeGroup participants assignedRoles scopedRoleMemberOf")],
  ["share", names("delegates delegators publish contentSharingSessions")],
  ["notify", names("notifications invite follow followers followings")],
  ["delivery preference", names("subscribeByMail unsubscribeByMail")],
  ["destructive", names(`deleteByThreadId deletePasswordSingleSignOnCredentials removeAllDevicesFromManagement
    wipeAndBlockManagedApps wipeManagedAppRegistrationByDeviceTag wipeManagedAppRegistrationsByAzureAdDeviceId
    wipeManagedAppRegistrationsByDeviceTag cancel cancelMediaProcessing cancelSecurityAction unpublish`)],
  ["record", names("record recordResponse StartRecording StartTranscription startRecording startTranscription")],
  ["send", names("chat chatOverStream sendDtmfTones playPrompt responses")],
  ["create", names(`acceptances acronyms activities activityStatistics activitystatistics agentCollections agentInstances
    agentRegistrations agents agreementAcceptances agreements alertRecords alertRules analyzedEmails appDefinitions
    appointments approvalItems approvalWorkflowProviders approvals assignments audioRoutingGroups bookingBusinesses
    bookingCurrencies bookingbusinesses bookmarks businessFlowTemplates businessFlows businessScenarios calendarView classifyFileJobs
    classifyTextJobs cloudAppSecurityProfiles cloudPcPools commands communities connections contentActivities controls
    conversations copilotTools createDeviceFromTemplate customQuestions customers dashboardCards dataLossPreventionPolicies
    detectionRules deviceTemplates endpoints domainSecurityProfiles emailThreatSubmissionPolicies emailThreats environments
    evaluateDlpPoliciesJobs evaluateLabelJobs events exactMatchDataStores exactMatchUploadAgents exportJobs extensions
    fileSecurityProfiles fileThreats files filterOperators functions groupLifecyclePolicies groups historyItems
    hostSecurityProfiles huntingSavedFunctions instances ipSecurityProfiles items jobs labels learningContents
    learningCourseActivities learningProviders localizations managedAppLogCollectionRequests meetings messageEvents
    messageRecipients mobileAppIntentAndStates multiActivitySubscriptions onPremEncryptedPayloads operations
    payloadResponse pfxRecryptionRequests pfxUserCertificates policyFiles policyTemplates programControlTypes
    programControls programs providerTenantSettings qnas requests responsibilities results retentionEventTypes
    retentionEvents rules schemaExtensions securityActions sensitiveTypes sensitivityLabels sensorDevices services
    sessions settings staffMembers steps sublabels subscriptions teamsApps threatAssessmentRequests transcripts
    uploadedStreams urlThreats usageRights userSecurityProfiles users verificationEvents versions workbooks zones`)],
  ["update", names(`addActivities addFavorite addLargeGalleryView answer changeAlertRecordsPortalNotificationAsSent
    changeScreenSharingRole commit connect convertExternalToInternalMemberUser disconnect endWorkingTime
    ingestTelemetry keepAlive logTeleconferenceDeviceQuality modify mute muteAll provision reauthorize recordDecisions
    redirect reject remediate removeFavorite renew renewGroup reportSyntheticMedia reprocessAssignments
    resetUnseenCount restore retryServiceProvisioning setPortalNotificationAsSent startHoldMusic startWorkingTime
    stopHoldMusic stopRecording stopTranscription StopRecording StopTranscription subscribeToTone transfer
    unblockManagedApps unfollow unmute updateRecordingStatus addSelfAsSponsor attest removeSelfAsSponsor`)],
  ["unresolved", names(`businessFlowsWithRequestsAwaitingMyDecision classifyExactMatches classifyFile
    decryptBuffer encryptBuffer exportPersonalData getPasswordSingleSignOnCredentials processContent processContentAsync
    shared signDigest trending used validatePassword verifySignature windows agentUser`)],
];

function effect(method: string, navigation: string[], leaf: string) {
  if (method === "GET") return "read";
  if (leaf === "$ref" && (method === "POST" || method === "DELETE")) {
    const change = navigation.some(p => ["members", "owners", "sponsors"].includes(p)) ? "membership" : "access";
    return (method === "POST" ? "add " : "remove ") + change;
  }
  if (method === "DELETE") return "destructive";
  if (method === "PUT" && leaf === "approverDelegate") return "share";
  if (method === "PATCH" && navigation.includes("delegates")) return "access change";
  if (method === "PATCH" || method === "PUT") return "update";
  if (method !== "POST") return;
  const action = leaf.split(".").at(-1) ?? leaf;
  return posts.find(([, keys]) => keys.has(action))?.[0];
}

function exclude(family: Family, evidence: string, reason: string): Family {
  return { ...family, status: "excluded", reason, evidence };
}

function classifyPath(row: Source, label: string): Family | undefined {
  if (!row.method || !row.path) return;
  const { root, target, navigation, leaf } = route(row);
  if (root === "search" && navigation[0] === "query") {
    if (row.method !== "POST" || row.path !== "/search/query") return;
    return { task: "search across selected resources", target: "signed-in user's authorized search sources",
      effect: "read", reason: "Check entity types, fields and access to each result independently." };
  }
  if (row.method === "POST" && (row.path === "/copilot/retrieval" || row.path === "/copilot/search")) {
    return { task: leaf === "search" ? "search with Copilot" : "retrieve source passages",
      target: "Copilot sources", effect: "read", reason: "Check source restrictions and licensing separately from Microsoft Search." };
  }
  if (root === "groups" && row.method === "POST" && ["subscribeByMail", "unsubscribeByMail"].includes(leaf)) {
    return { task: leaf === "subscribeByMail" ? "subscribe to group mail" : "unsubscribe from group mail",
      target: "signed-in user's delivery for the specified group", effect: "delivery preference" };
  }
  const action = row.method === "POST" && leaf === "calls" ? "notify" : effect(row.method, navigation, leaf);
  if (!action) return;
  const resource = navigation.length ? navigation.join(" / ") : root;
  const item = /\/\{[^/]+\}\/?$/.test(row.path) ? " item" : "";
  const family = { task: label + " · " + row.method + " " + resource + item, target, effect: action };
  const outside = disposition(row) ?? administration(row);
  if (outside) return exclude(family, outside.evidence, outside.reason);
  const pages = row.kind === "operation" ? row.documentation : [row.documentation];
  const evidence = pages.find(p => /^(?:intune-raimportcerts-|schemaextension-|directorysetting-|workplacesensordevice-|workplace-.*sensordevices|networkaccess-filteringpolicylink-)/.test(p));
  if (evidence) return exclude(family, evidence, "Device, schema or directory configuration is outside delegated productivity tasks.");
  if ((root === "app" || root === "communications") && navigation[0] === "calls" && pages.length === 1) {
    const [page] = pages;
    if (page && /^(application-post-calls$|call-|participant-|audioroutinggroup-|contentsharingsession-|addlargegalleryviewoperation-)/.test(page)) {
      return exclude(family, page, "The pinned call-control table explicitly marks work-account delegation unsupported.");
    }
  }
  if (root === "agentRegistry" && pages.length === 1 && pages[0]?.startsWith("agent")) {
    return exclude(family, pages[0], "Registration of agents and agent collections is outside productivity operations.");
  }
  if (root === "external" && row.method !== "GET" && pages.length === 1 && pages[0]?.startsWith("externalconnectors-")) {
    return exclude(family, pages[0], "Connector provisioning and direct index management are separate from searching user-accessible results.");
  }
  if (root === "search" && row.method !== "GET" && pages.length === 1 && pages[0]?.startsWith("search-")) {
    return exclude(family, pages[0], "Editing tenant-wide search answers is outside user search.");
  }
  if (root === "security" && pages.length === 1 && pages[0] &&
      ["agenticSecurity", "automation", "contentManagement", "collaboration", "alerts_V2", "dataDiscovery"].includes(navigation[0] ?? "")) {
    return exclude(family, pages[0], "Tenant incident investigation, remediation or security content administration.");
  }
  const directoryPage = pages.find(p => ["user-post-users", "user-delete", "group-post-groups", "group-delete",
    "user-getpasswordsinglesignoncredentials", "user-deletepasswordsinglesignoncredentials",
    "group-getpasswordsinglesignoncredentials", "group-deletepasswordsinglesignoncredentials"].includes(p));
  if (directoryPage) return exclude(family, directoryPage, "Directory provisioning or sign-on credential administration.");
  if (pages.includes("cloudcommunications-getallonlinemeetingmessages")) {
    return exclude(family, "cloudcommunications-getallonlinemeetingmessages", "Meeting message export requires application access.");
  }
  if (row.method === "GET" && (row.path === "/users" || row.path === "/groups")) {
    return { ...family, reason: "Require a bounded lookup for a user task and disallow directory inventory." };
  }
  if (row.method === "GET" && navigation[0] === "insights") {
    return { ...family, reason: "Check service retirement and enforce each underlying item's access before projection." };
  }
  if (action === "unresolved") return { ...family, reason: "Verify the POST contract and side effects before assigning a capability." };
  return family;
}

function service(id: string, label: string, roots: string, properties: string): Rule {
  const services = names(roots);
  const allowed = names(properties);
  return { id, classify(row) {
    if (!row.path) return;
    const { root, navigation } = route(row);
    if (!services.has(root)) return;
    const first = navigation[0] ?? "@";
    if (!allowed.has(first)) return;
    return classifyPath(row, label);
  } };
}

const accounts = "me users groups";
export const area: Area = {
  topic: "Cross-workload review",
  rules: [
    { id: "missing-template", classify(row) {
      if (row.kind !== "documentation" || row.path || row.method) return;
      if (!/^intune-partnerintegration-(appvulnerabilitymanageddevice|appvulnerabilitymobileapp|vulnerablemanageddevice)-(create|delete|get|list|update)$/.test(row.documentation)
        && row.documentation !== "security-auditlogquery-get") return;
      return exclude({ task: row.documentation, target: "tenant administration", effect: "unresolved" },
        row.documentation, "This page covers managed device vulnerabilities or audit log administration and supplies no usable request template.");
    } },
    service("search", "Microsoft Search", "search", "@ query bookmarks acronyms qnas"),
    service("directory", "Profile or group lookup and maintenance", accounts, `@ $count delta extensions
      microsoft.graph.AgentUser microsoft.graph.agentUser getByIds getAvailableExtensionProperties validateProperties
      getUserOwnedObjects createdOnBehalfOf createdObjects ownedObjects responsibilities accessibleTenants invitedBy`),
    service("membership", "Membership and ownership", accounts, `checkMemberGroups checkMemberObjects evaluateDynamicMembership
      getMemberGroups getMemberObjects joinedGroups memberOf members membersWithLicenseErrors owners transitiveMemberOf
      transitiveMembers sponsors sponsorOf scopedRoleMemberOf`),
    service("group-mail", "Group delivery and preferences", "groups",
      "acceptedSenders rejectedSenders addFavorite removeFavorite resetUnseenCount subscribeByMail unsubscribeByMail"),
    service("personal", "Activity and preferences", accounts, `activities analytics approvals cloudClipboard communications
      employeeExperience insights notifications print settings solutions trendingAround`),
    service("account-controls", "Account controls", accounts, `agreementAcceptances appRoleAssignedResources checkGrantedPermissionsForApp
      cloudLicensing cloudPcPools convertExternalToInternalMemberUser dataSecurityAndGovernance deletePasswordSingleSignOnCredentials
      endpoints exportDeviceAndAppManagementData exportPersonalData getEffectiveDeviceEnrollmentConfigurations
      getLoggedOnManagedDevices getManagedAppBlockedUsers getManagedAppDiagnosticStatuses getManagedAppPolicies
      getManagedDevicesWithAppFailures getManagedDevicesWithFailedOrPendingApps getPasswordSingleSignOnCredentials
      groupLifecyclePolicies identityGovernance identityVerificationStatus informationProtection isManagedAppUserBlocked
      lifecycle managedAppLogCollectionRequests microsoft.graph.identityGovernance.addSelfAsSponsor microsoft.graph.identityGovernance.attest
      microsoft.graph.identityGovernance.removeSelfAsSponsor mobileAppIntentAndStates oauth2PermissionGrants onPremisesSyncBehavior
      removeAllDevicesFromManagement renew restore retrieveManagedDevicesWithAppInstallationIssues retryServiceProvisioning
      security serviceProvisioningErrors unblockManagedApps usageRights validatePassword windowsInformationProtectionDeviceRegistrations
      wipeAndBlockManagedApps wipeManagedAppRegistrationByDeviceTag wipeManagedAppRegistrationsByAzureAdDeviceId wipeManagedAppRegistrationsByDeviceTag`),
    service("calls", "Call control", "communications app", "@ calls getAllOnlineMeetingMessages"),
    service("copilot", "Copilot activity", "copilot", "@ agentRegistrations agents communications conversations interactionHistory retrieval search settings users"),
    service("business", "Approvals and scheduling", "solutions", "@ approval bookingBusinesses bookingCurrencies bookingbusinesses businessScenarios"),
    service("engagement", "Employee engagement", "employeeExperience", "@ communities engagementAsyncOperations goals learningCourseActivities learningProviders roles"),
    service("connectors", "External content", "connections external", "@ $count groups items operations quota schema connections"),
    service("protection", "Data classification and protection", "informationProtection informationprotection dataClassification",
      `@ classifyExactMatches classifyFile classifyFileJobs classifyTextJobs evaluateDlpPoliciesJobs evaluateLabelJobs
      exactMatchDataStores exactMatchUploadAgents jobs sensitiveTypes sensitivityLabels bitlocker dataLossPreventionPolicies
      decryptBuffer encryptBuffer policy sensitivityPolicySettings signDigest threatAssessmentRequests verifySignature`),
    service("security", "Security operations", "security threatSubmission monitoring",
      `@ agenticSecurity alerts_V2 automation cloudAppSecurityProfiles collaboration contentManagement dataDiscovery
      dataSecurityAndGovernance domainSecurityProfiles fileSecurityProfiles getHuntingSchema getHuntingSchemaTables
      getRunHuntingQuery hostSecurityProfiles huntingSavedFunctions informationProtection ipSecurityProfiles
      microsoft.graph.security.getHuntingSchema microsoft.graph.security.getHuntingSchemaTables
      microsoft.graph.security.getRunHuntingQuery microsoft.graph.security.runHuntingQuery providerTenantSettings rules
      runHuntingQuery securityActions triggerTypes triggers userSecurityProfiles workbooks zones emailThreatSubmissionPolicies
      emailThreats fileThreats urlThreats alertRecords alertRules`),
    service("business-services", "Business services", "approvalWorkflowProviders businessFlowTemplates bookingBusinesses bookingCurrencies",
      `@ $count businessFlows businessFlowsWithRequestsAwaitingMyDecision policyTemplates appointments calendarView
      customQuestions customers getStaffAvailability publish services staffMembers unpublish`),
    service("governance", "Governance", "agreementAcceptances agreements programControls programControlTypes programs", "@ $count acceptances file files program controls"),
    service("apps", "Application integration", "appCatalogs agents agentRegistry subscriptions schemaExtensions",
      "@ $count teamsApps agentCardManifests agentCollections agentInstances copilotTools discoverCopilotTools getVapidPublicKey reauthorize"),
    service("device", "Device and network settings", "commands payloadResponse workplace onPremEncryptedPayloads pfxRecryptionRequests pfxUserCertificates network filteringProfiles templates",
      "@ $count responsepayload policies sensorDevices deviceTemplates"),
    service("settings", "Service settings", "settings storage functions filterOperators", "@ $count settings"),
    service("activity", "Activity metrics", "activitystatistics userInsights messageEvents messageRecipients", "@ $count events daily"),
  ],
};

// The directory route also supports inventory. Only the exact mail predicate is approved here.
const lookup = reads.find(read => read.operation.op === "people.directory.lookup")?.transport;
assert(lookup && lookup.path === "/users" && lookup.operationId === "users.user.ListUser");
export const resolutions: readonly Resolution[] = [
  ...groupMailProofs,
  ...groupDirectoryProofs,
  {
    ...lookup, kind: "selected", sourceId: "v1.0:users.user.ListUser", transportId: lookup.id,
    siblings: [{
      ...memberLookup.transport, kind: "selected", sourceId: "v1.0:users.user.ListUser", transportId: memberLookup.transport.id,
      reason: "Verify one exact email match as a current member for delegated Inbox reads. Membership alone grants no mailbox access.",
    }, {
      ...calendarMemberLookup.transport, kind: "selected", sourceId: "v1.0:users.user.ListUser", transportId: calendarMemberLookup.transport.id,
      reason: "Verify an active member for delegated primary calendar reads. The calendar request separately checks access.",
    }, {
      ...peopleMemberLookup.transport, kind: "selected", sourceId: "v1.0:users.user.ListUser", transportId: peopleMemberLookup.transport.id,
      reason: "Verify an active member for colleague reads. Access to a known shared contact folder requires a separate check.",
    }],
    reason: "Require one exact SMTP mail match and verify every row with User.ReadBasic.All. Return name and mail only.",
  },
  {
    ...lookup, kind: "alternate", sourceId: "beta:users.user.ListUser", version: "beta", transportId: lookup.id,
    reason: "Same user directory, mandatory mail equality, User.ReadBasic.All, name and mail fields, and token paging.",
  },
];
