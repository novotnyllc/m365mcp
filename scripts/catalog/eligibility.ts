import assert from "node:assert/strict";
import { documentedRequests, restrictedNavigation } from "./eligibility-restrictions.ts";
import { assertEligibleCounterparts as assertPageTasks, pageStream } from "./eligibility-onenote.ts";
import { accountDisposition, accountTasks } from "./eligibility-account.ts";
import { assertInsightTasks, insightDisposition } from "./eligibility-insights.ts";
import { countReview } from "./eligibility-counts.ts";
import { assertProjectionTasks, projectionMutation } from "./eligibility-projections.ts";
import { assertStatusReads, statusMutation } from "./eligibility-status.ts";
import { operationConflict, operationTasks } from "./eligibility-operation.ts";
import { teamRecovery, recoveryTasks } from "./eligibility-team-recovery.ts";
import { teamState, teamStateTasks } from "./eligibility-team-state.ts";
import { templateActivity } from "./eligibility-template.ts";
import { assertGovernanceTasks } from "./areas/cross-workload.governance.ts";
import { administrativeAction } from "./eligibility-administration.ts";
import { assertSurvivingTasks } from "./eligibility-routes.ts";
import { applicationGrant, grantTasks } from "./eligibility-grants.ts";
import { management, managementTasks } from "./eligibility-management.ts";
import { folderStream, folderTasks } from "./eligibility-folder.ts";
import { storeSetCount } from "./eligibility-platform.ts";
import { embeddedAdministration } from "./eligibility-embedded.ts";
import { generatedMutation } from "./eligibility-generated.ts";
import { applicationData } from "./eligibility-application.ts";
import type { Evidence, Source } from "./families.ts";

type Metadata = { retirement?: string; removalDate?: string; description?: string };
type Finding = { kind: "excluded"; evidence: string; reason: string } |
  { kind: "pending"; evidence?: string; reason: string };

function exclude(evidence: string, reason: string): Finding {
  return { kind: "excluded", evidence, reason };
}

// Reviewed against the pinned API reference. Only these no-argument GET functions
// omit the final () in the documented request. The route and version matter:
// the generated deletedTeam function links to the active channel page instead.
const deniedFunctions = new Map([
  ["/teams/{team-id}/channels/getAllMessages()", "channel-getallmessages"],
  ["/teams/{team-id}/channels/getAllRetainedMessages()", "channel-getallretainedmessages"],
  ["/teamwork/deletedTeams/{deletedTeam-id}/channels/getAllMessages()", "deletedteam-getallmessages"],
  ["/users/{user-id}/chats/getAllMessages()", "chats-getallmessages"],
  ["/users/{user-id}/chats/getAllRetainedMessages()", "chat-getallretainedmessages"],
  ["/users/{user-id}/teamwork/getAllRetainedTargetedMessages()", "userteamwork-getallretainedtargetedmessages"],
  ["/users/{user-id}/teamwork/getAllTargetedMessages()", "userteamwork-getalltargetedmessages"],
  ["/sites/delta()", "site-delta"],
  ["/sites/getAllSites()", "site-getallsites"],
  ["/communications/getAllOnlineMeetingMessages()", "cloudcommunications-getallonlinemeetingmessages"],
]);

// Match explicit service withdrawals, not deprecated:true, preview flags, or
// arbitrary dates. A changed bulletin requires a new review of the pinned YAML.
const withdrawals = new Map<string, [string, RegExp, string]>([
  ["2020-08/Outlook_Tasks", ["2023-02-20", /^\/(?:me|users\/\{user-id\})\/outlook\/(?:tasks|taskFolders|taskGroups)(?:\/|$)/,
    "The Outlook tasks API is deprecated and will stop returning data on February 20, 2023."]],
  ["2021-02/Beta_SensitivityLabels", ["2022-08-15", /^(?:\/(?:me|users\/\{user-id\}|(?:groups\/\{group-id\}\/)?sites\/\{site-id\}))?\/informationProtection\/(?:policy|decryptBuffer|encryptBuffer|signDigest|verifySignature)(?:\/|$)/,
    "This API will no longer be accessible,"]],
  ["2023-03/Notification_Deprecation", ["2023-03-20", /^\/(?:me|users\/\{user-id\})\/notifications(?:\/|$)/,
    "The Graph Notification API is deprecated and will stop returning data on March 20, 2023."]],
  ["2024-04/meetingRegistrationDeprecation", ["2024-12-12", /^\/(?:app|communications|me|users\/\{user-id\})\/onlineMeetings\/\{onlineMeeting-id\}\/registration(?:\/|$)/,
    "The meetingRegistrationBase Entity is deprecated and will stop returning data on Dec 12th, 2024."]],
  ["2022-09/Mark_As_Junk", ["2025-12-30", /\/messages\/\{message-id\}\/markAsJunk$/,
    "The MarkAsJunk API is deprecated and will stop working from Dec 30, 2025."]],
  ["2022-09/Mark_As_Not_Junk", ["2025-12-30", /\/messages\/\{message-id\}\/markAsNotJunk$/,
    "The MarkAsNotJunk API is deprecated and will stop working from Dec 30, 2025."]],
]);

function withdrawn(row: Source, metadata?: Metadata) {
  if (row.kind !== "operation" || row.version !== "beta" || !metadata?.retirement) return;
  const bulletin = withdrawals.get(metadata.retirement);
  if (!bulletin) return;
  const [date, route, notice] = bulletin;
  if (metadata.retirement.startsWith("2022-09/") && (row.method !== "POST" ||
      !/^\/(?:me|users\/\{user-id\})(?:\/mailFolders\/\{mailFolder-id\}(?:\/childFolders\/\{mailFolder-id1\})?)?\/messages\//.test(row.path))) return;
  if (date === metadata.removalDate && route.test(row.path) && metadata.description?.startsWith(notice)) {
    return exclude(row.id + "#x-ms-deprecation/" + metadata.retirement,
      "The pinned operation explicitly declares service withdrawal with removalDate " + date + ".");
  }
}

// Scope decisions concern the target, independently of which roles or scopes
// could authorize it. Keep user-context search, membership and meeting artifacts.
type Boundary = [route: RegExp, resource: string, target: string];
// Intune user methods also appear on /me and /users in generated metadata.
// Classify the management task from its versioned resource description without
// claiming that the generated selector is a supported transport.
const intune = new Map([
  ["GET getManagedAppDiagnosticStatuses", "mam"],
  ["GET getManagedAppPolicies", "mam"],
  ["GET exportDeviceAndAppManagementData", "onboarding"],
  ["GET getManagedDevicesWithAppFailures", "troubleshooting"],
  ["POST removeAllDevicesFromManagement", "devices"],
  ["POST wipeManagedAppRegistrationsByDeviceTag", "mam"],
]);
const betaIntune = new Map([
  ...intune,
  ["GET getLoggedOnManagedDevices", "devices"],
  ["GET getEffectiveDeviceEnrollmentConfigurations", "onboarding"],
  ["GET getManagedDevicesWithFailedOrPendingApps", "troubleshooting"],
  ["GET retrieveManagedDevicesWithAppInstallationIssues", "troubleshooting"],
  ["GET isManagedAppUserBlocked", "mam"],
  ["POST unblockManagedApps", "mam"],
  ["POST wipeAndBlockManagedApps", "mam"],
  ["POST wipeManagedAppRegistrationByDeviceTag", "mam"],
  ["POST wipeManagedAppRegistrationsByAzureAdDeviceId", "mam"],
]);

function deviceAdministration(version: string, method: string, path: string) {
  if (version === "beta" && method === "GET" && /^\/users\/getManagedAppBlockedUsers(?:\(\))?$/.test(path)) return "mam";
  const match = /^\/(?:me|users\/\{(?:user-id)?\})\/(\w+)(\(\)|\(skip=\{skip\},top=\{top\}\))?$/.exec(path);
  if (!match || (match[2] && method !== "GET")) return;
  if (match[2] && match[2] !== "()" && match[1] !== "exportDeviceAndAppManagementData") return;
  return (version === "beta" ? betaIntune : intune).get(method + " " + match[1]);
}

const administrative: Boundary[] = [
  [/^\/(?:app|communications)\/calls(?:\/|$)/, "call", "Application-owned calling bot sessions and media control"],
  [/^\/communications\/callRecords(?:\/|$)/, "callrecords-api-overview", "Organization-wide telephony diagnostics and usage reports"],
  [/^\/agreements(?:\/|$)/, "agreement", "Tenant terms of use management"],
  [/^\/(?:me\/|users\/\{user-id\}\/)?agreementAcceptances(?:\/|$)/, "agreementacceptance", "Terms of use compliance records"],
  [/^\/schemaExtensions(?:\/|$)/, "schemaextension", "Directory schema registration"],
  [/^\/groups\/\{group-id\}\/membersWithLicenseErrors(?:\/|$)/, "group", "Group license assignment failures"],
  [/^\/groups\/\{group-id\}\/groupLifecyclePolicies(?:\/|$)/, "grouplifecyclepolicy", "Group lifecycle policy management"],
  [/^\/(?:me|users\/\{user-id\})\/scopedRoleMemberOf(?:\/|$)/, "scopedrolemembership", "Administrative role membership inventory"],
  [/^\/(?:me|users\/\{user-id\})\/oauth2PermissionGrants(?:\/|$)/, "oauth2permissiongrant", "Application consent grants"],
  [/^\/(?:me|users\/\{user-id\})\/appRoleAssignedResources(?:\/|$)/, "approleassignment", "Application role assignments"],
  [/^\/(?:me|(?:users|groups|contacts)\/\{[^/]+\})\/serviceProvisioningErrors(?:\/|$)/, "serviceprovisioningerror", "Directory provisioning errors"],
  [/^\/security\/triggers\/retentionEvents(?:\/|$)/, "security-retentionevent", "Retention label event administration"],
  [/^\/security\/triggerTypes\/retentionEventTypes(?:\/|$)/, "security-retentioneventtype", "Retention event type configuration"],
  [/^\/security\/(?:rules|collaboration|automation|agenticSecurity|contentManagement|dataDiscovery|alerts_V2|workbooks|zones|huntingSavedFunctions|securityActions|cloudAppSecurityProfiles|domainSecurityProfiles|fileSecurityProfiles|hostSecurityProfiles|ipSecurityProfiles|providerTenantSettings|userSecurityProfiles)(?:\/|$)/,
    "security", "Security operations, investigation and policy administration"],
  [/^\/security\/(?:microsoft\.graph\.security\.)?(?:runHuntingQuery|getHuntingSchema|getHuntingSchemaTables|getRunHuntingQuery)(?:\(|$)/,
    "security", "Security threat hunting"],
  [/^\/(?:external\/)?connections(?:$|\/\$count$|\/\{externalConnection-id\}(?:$|\/(?:groups|operations|schema|quota)(?:\/|$)))/,
    "externalconnectors-externalconnection", "Search connector provisioning, indexing configuration and access lists"],
];

const betaAdministration: Boundary[] = [
  [/^\/(?:programs|programControls|programControlTypes)(?:\/|$)/, "program", "Entra access review administration"],
  [/^\/agentRegistry(?:\/|$)/, "agentregistry", "Organization agent registry management"],
  [/^\/settings(?:\/|$)/, "directorysetting", "Directory configuration"],
  [/^\/(?:me|users\/\{user-id\})\/cloudPcPools(?:\/|$)/, "cloudpcpool", "Cloud PC pool management"],
  [/^\/(?:me|(?:users|groups|contacts)\/\{[^/]+\})\/onPremisesSyncBehavior(?:\/|$)/, "onpremisessyncbehavior", "Directory synchronization settings"],
  [/^\/(?:me|users\/\{user-id\})\/managedAppLogCollectionRequests(?:\/|$)/, "intune-mam-managedapplogcollectionrequest", "Managed app diagnostic log collection"],
  [/^\/(?:me|users\/\{user-id\})\/mobileAppIntentAndStates(?:\/|$)/, "intune-troubleshooting-mobileappintentandstate", "Mobile app deployment diagnostics"],
  [/^\/(?:me|users\/\{user-id\})\/windowsInformationProtectionDeviceRegistrations(?:\/|$)/, "intune-mam-windowsinformationprotectiondeviceregistration", "Windows device registration"],
  [/^\/(?:me|users\/\{user-id\})\/identityVerificationStatus(?:\/|$)/, "identityverificationstatus", "Directory identity verification records"],
  [/^\/(?:me|users\/\{\})\/cloudLicensing(?:\/|$)/, "cloudlicensing-usercloudlicensing", "User licensing administration"],
  [/^\/groups\/\{\}\/cloudLicensing(?:\/|$)/, "cloudlicensing-groupcloudlicensing", "Group licensing administration"],
];
const betaBoundaries = [...administrative, ...betaAdministration];

function resourceLimit({ path, version, method }: { path: string; version: string; method: string }) {
  const resource = (slug: string, reason: string) => exclude(version + ":resources/" + slug + ".md", reason);
  if (method === "GET") {
    if (path === "/drives/{drive-id}/items/{driveItem-id}/workbook/operations") {
      return resource("workbook", "Excel supports tracking a specific long-running operation but forbids listing operations.");
    }
    if (/^\/(?:me|users\/\{user-id\}|groups\/\{group-id\}(?:\/sites\/\{site-id\})?|sites\/\{site-id\})\/onenote\/(?:operations|resources(?:\/\{onenoteResource-id\})?)$/.test(path)) {
      if (path.endsWith("/{onenoteResource-id}")) {
        return resource(version === "beta" ? "onenoteresource" : "resource",
          "OneNote supports resource bytes but explicitly rejects JSON resource retrieval.");
      }
      return resource("onenote", "OneNote explicitly rules out listing this collection.");
    }
    if (/^\/(?:external\/)?connections\/\{externalConnection-id\}\/items\/\{externalItem-id\}\/activities$/.test(path)) {
      return resource("externalconnectors-externalitem", "The external item activities relationship is explicitly write-only.");
    }
    if (path === "/shares/{sharedDriveItem-id}/items") {
      return resource("shareddriveitem", "The items collection of a sharing root cannot be enumerated.");
    }
    if (/^\/(?:groups\/\{group-id\}\/)?sites\/\{site-id\}(?:\/getByPath\(path='\{path\}'\))?\/items$/.test(path)) {
      return resource("site", "The site items relationship supports addressing individual items but forbids enumeration.");
    }
    if (version === "beta" && path === "/planner/goals/{plannerGoal-id}/tasks") {
      return resource("plannergoal", "The goal tasks relationship explicitly disallows direct retrieval.");
    }
  }
  if (version === "beta" && (method === "POST" && path === "/planner/goals" ||
      (method === "PATCH" || method === "DELETE") && path === "/planner/goals/{plannerGoal-id}")) {
    return resource("plannergoal", "Third-party applications may read Planner goals but cannot create, update or delete them.");
  }
  if (method === "POST" && /^\/groups\/\{group-id\}\/(?:calendar\/)?events\/\{event-id\}\/(?:accept|tentativelyAccept|decline|dismissReminder|snoozeReminder|attachments(?:\/createUploadSession)?)$/.test(path)) {
    return resource("event", "Graph restricts invitation responses, reminders and adding attachments to user calendars.");
  }
  const management = deviceAdministration(version, method, path);
  if (management) {
    return resource("intune-" + management + "-user", "Intune device and application administration is outside productivity scope.");
  }
  for (const [route, slug, target] of version === "beta" ? betaBoundaries : administrative) {
    if (route.test(path)) return resource(slug, "Excluded from the productivity catalog (" + target + ").");
  }
}

// A typed cast changes the target. Visiting a user's directory role or the
// service principal behind an owner is distinct from finding a colleague.
type ResourceFact = [slug: string, statement: string, task: string];
const casts = new Map<string, ResourceFact>([
  ["application", ["application", "Represents an application.", "Application registration inventory"]],
  ["servicePrincipal", ["serviceprincipal", "an instance of an application in a directory", "Enterprise application inventory"]],
  ["directoryRole", ["directoryrole", "Microsoft Entra directory role", "Administrative role inventory"]],
  ["administrativeUnit", ["administrativeunit", "An administrative unit provides a conceptual container", "Directory administrative unit inventory"]],
  ["device", ["device", "Represents a device registered in the", "Directory device inventory"]],
]);

const accountMaintenance = new Map<string, string>([
  ["restore", "directory-deleteditems-restore"],
  ["retryServiceProvisioning", "user-retryserviceprovisioning"],
  ["exportPersonalData", "user-exportpersonaldata"],
  ["microsoft.graph.identityGovernance.attest", "user-attest"],
  ["microsoft.graph.identityGovernance.addSelfAsSponsor", "user-addselfassponsor"],
  ["microsoft.graph.identityGovernance.removeSelfAsSponsor", "user-removeselfassponsor"],
]);

function directoryTarget(path: string, method: string, version: string): ResourceFact | undefined {
  const action = /^\/(?:me|users\/\{\})\/([\w.]+)$/.exec(path)?.[1];
  if (method === "POST" && action) {
    const api = accountMaintenance.get(action);
    if (api) return ["user", "../api/" + api + ".md", "Directory account maintenance and guest governance"];
    if (version === "beta" && action === "convertExternalToInternalMemberUser") {
      return ["user", "user-convertexternaltointernalmemberuser.md", "Directory account conversion"];
    }
  }
  if (/^\/(?:me|users\/\{\})\/sponsors(?:\/|$)/.test(path)) {
    return ["user", "The users and groups responsible for this guest", "Guest privilege sponsors"];
  }
  if (/^\/(?:me|users\/\{\})\/sponsorOf(?:\/|$)/.test(path)) {
    return ["user", "Directory objects that this user sponsors", "Directory sponsorship inventory"];
  }
  if (method === "POST" && path === "/groups/{}/restore") {
    return ["group", "directory-deleteditems-restore.md", "Deleted directory group restoration"];
  }
  if (version !== "beta") return;
  if (/^\/groups\/\{\}\/sponsorOf(?:\/|$)/.test(path)) {
    return ["group", "directory objects that the group directly sponsors", "Group sponsorship inventory"];
  }
  if (method === "POST" && path === "/users/validatePassword") {
    return ["user", "user-validatepassword.md", "Directory password policy"];
  }
  if (method === "POST" && /^\/me\/(?:get|delete)PasswordSingleSignOnCredentials$/.test(path)) {
    return ["passwordsinglesignoncredentialset", "credentials that completely define a sign in flow", "Single sign-on credential management"];
  }
  if (/^\/(?:me|users\/\{\})\/appRoleAssignedResources\(appId='\{\}'\)$/.test(path)) {
    return ["user", "user-list-approleassignedresources.md", "Application role assignment inventory"];
  }
}

function administrativeTarget(path: string, method: string): ResourceFact | undefined {
  if (method === "GET") {
    const cast = /^\/(?:me|(?:groups|users|contacts)\/\{\})\/(?:createdObjects|ownedObjects|memberOf|transitiveMemberOf|members|owners|transitiveMembers)(?:\/\{\})?\/graph\.(\w+)(?:\/\$count)?$/.exec(path);
    if (cast?.[1]) return casts.get(cast[1]);
    // These diagnostics belong to the directory object even when reached
    // through a document, team or community. Leave the user and group intact.
    if (/\/(?:createdByUser|lastModifiedByUser|user|group|owners\/\{\})\/serviceProvisioningErrors(?:\/\$count)?$/.test(path)) {
      return ["serviceprovisioningerror", "abstract base type for service provisioning errors", "Directory provisioning diagnostics"];
    }
  }
  if (/^\/users\/microsoft\.graph\.[aA]gentUser(?:\/|$)/.test(path)) {
    return ["agentuser", "user identity in Microsoft Entra ID designed for AI-powered applications", "Entra agent identity management"];
  }
  if (/^\/(?:me|users\/\{\})\/lifecycle(?:\/|$)/.test(path)) {
    return ["identitygovernance-useridentitylifecycle", "user governed by lifecycle policies", "Identity lifecycle policy and compliance"];
  }
  if (/^\/(?:employeeExperience\/roles|(?:me|users\/\{\})\/employeeExperience\/assignedRoles)(?:\/\{\})?(?:\/members(?:\/\{\})?)?(?:\/\$count)?$/.test(path)) {
    return ["engagementrole", "predefined Viva Engage role", "Viva Engage role assignments"];
  }
  if (/^\/search\/acronyms(?:\/|$)/.test(path)) {
    return ["search-acronym", "an administrative answer in Microsoft Search", "Organization search acronym administration"];
  }
  if (/^\/search\/bookmarks(?:\/|$)/.test(path)) {
    return ["search-bookmark", "an administrative answer in Microsoft Search", "Organization search bookmark administration"];
  }
  if (/^\/search\/qnas(?:\/|$)/.test(path)) {
    return ["search-qna", "Q&As are administrative answer results", "Organization search answer administration"];
  }
  if (/^\/subscriptions(?:\/|$)/.test(path)) {
    return ["subscription", "allows a client app to receive change notifications", "Client application notification subscriptions"];
  }
  if (/^\/(?:(?:me|users\/\{\})\/)?informationProtection\/bitlocker(?:\/|$)/.test(path)) {
    return ["bitlocker", "BitLocker", "BitLocker key administration"];
  }
}

// Match the owning service before interpreting names shared with user tasks.
// For example, a Project Rome history item and a Planner history item are distinct.
const otherServices: [RegExp, ...ResourceFact][] = [
  [/^\/(?:me|users\/\{\})\/dataSecurityAndGovernance\/activities$/,
    "activitiescontainer", "activity logs related to Microsoft Purview data security and governance", "Purview audit log management"],
  [/^\/(?:me|users\/\{\})\/dataSecurityAndGovernance\/activities\/contentActivities(?:\/\{\}|\/\$count)?$/,
    "contentactivity", "audit data from content processing for Microsoft Purview", "Purview audit records"],
  [/^\/(?:me|users\/\{\})\/cloudClipboard(?:\/|$)/,
    "cloudclipboardroot", "collection of Cloud Clipboard items", "Cloud Clipboard synchronization"],
  [/^\/(?:me|users\/\{\})\/settings\/windows(?:\/|$)/,
    "windowssetting", "settings from the Windows operating system", "Windows settings backup and synchronization"],
  [/^\/(?:me|users\/\{\})\/activities(?:\/|$)/,
    "projectrome-activity", "a single activity within an app", "Project Rome application activity and history"],
  [/^\/employeeExperience\/learningProviders(?:\/|$)/,
    "learningprovider", "a learning provider in Viva learning", "Viva Learning provider catalog and course records"],
  [/^\/(?:(?:me|users\/\{\})\/)?employeeExperience\/learningCourseActivities(?:\(|\/|$)/,
    "learningcourseactivity", "activities that are part of an employee learning course", "Viva Learning course activity"],
  [/^\/employeeExperience\/communities(?:\/\{\})?(?:\/owners(?:\/\{\}|\([^/]+\))?)?(?:\/\$count)?$/,
    "community", "a community in Viva Engage", "Standalone Viva Engage communities and ownership"],
  [/^\/employeeExperience\/engagementAsyncOperations(?:\/|$)/,
    "engagementasyncoperation", "status of a Viva Engage async operation", "Viva Engage operation tracking"],
  [/^\/functions(?:\/|$)/,
    "synchronization-attributemappingfunctionschema", "an attribute mapping to transform values during synchronization", "Directory synchronization function schemas"],
  [/^\/filterOperators(?:\/|$)/,
    "synchronization-filteroperatorschema", "an operator that can be used in a filter", "Directory synchronization filter schemas"],
];

const betaServices: [RegExp, ...ResourceFact][] = [
  ...otherServices,
  [/^\/workplace\/sensorDevices(?:\/|$|\(deviceId='\{\}'\)$)/,
    "workplacesensordevice", "hardware capable of hosting multiple sensors", "Workplace sensor fleet management"],
  [/^\/employeeExperience\/goals(?:\/|$)/,
    "goals", "goals container in a Viva Goals organization", "Viva Goals exports"],
  [/^\/(?:me|users\/\{\})\/employeeExperience\/storyline(?:\/|$)/,
    "storyline", "storyline for following and engagement features", "Viva Engage storyline follows"],
  [/^\/monitoring(?:\/|$)/,
    "devicemanagement-monitoring", "Microsoft Endpoint Manager admin center", "Device management alerts"],
  [/^\/templates\/deviceTemplates(?:\/|$)/,
    "devicetemplate", "property values that are common to a set of device objects", "Device template administration"],
  [/^\/threatSubmission\/emailThreatSubmissionPolicies(?:\/|$)/,
    "security-emailthreatsubmissionpolicy", "guidelines of an organization to report potential threats", "Organization threat reporting policy"],
  [/^\/(?:me|users\/\{\})\/usageRights(?:\/|$)/,
    "usageright", "usageRight a user/device has assigned", "Directory licensing inventory"],
];

function otherTarget(path: string, method: string, version: string): ResourceFact | undefined {
  for (const [route, slug, statement, task] of version === "beta" ? betaServices : otherServices) {
    if (route.test(path)) return [slug, statement, task];
  }
  if (method !== "GET" && /^\/(?:external\/)?connections\/\{\}\/items(?:\/\{\})?$/.test(path)) {
    return ["externalconnectors-externalitem", "An item added to a Microsoft Graph connection", "Connector index maintenance"];
  }
  if (method !== "GET" && /^\/(?:external\/)?connections\/\{\}\/items\/\{\}\/(?:activities(?:\/\{\})?|microsoft\.graph\.externalConnectors\.addActivities)$/.test(path)) {
    return ["externalconnectors-externalactivity", "a record of a user interaction with an externalItem object", "Connector activity ingestion"];
  }
  // This namespace contains administrator-defined labels, distinct from
  // assigning a label to an item or evaluating how it would apply.
  if (version === "beta" && ["POST", "PATCH", "DELETE"].includes(method) &&
      /^\/(?:(?:me|users\/\{\})\/)?security\/informationProtection\/sensitivityLabels(?:\/\{\})?$/.test(path)) {
    return ["security-sensitivitylabel", "The admin-defined description for the label", "Purview sensitivity label definition management"];
  }
  if (method !== "GET" && /^\/appCatalogs\/teamsApps(?:\/|$)/.test(path)) {
    return ["teamsapp", "an app in the Microsoft Teams app catalog", "Teams app catalog publishing and maintenance"];
  }
  // Store-wide settings are distinct from group, set and term operations.
  // A group can be scoped to a site collection, including under a global URL.
  if (method !== "GET" && /^(?:\/(?:groups\/\{\}\/)?sites\/\{\}(?:\/getByPath\(path='\{\}'\))?)?\/termStore(?:s(?:\/\{\})?)?$/.test(path)) {
    return ["termstore-store", "Default language of the term store", "Taxonomy store administration"];
  }
  if (/^\/security\/dataSecurityAndGovernance(?:\/protectionScopes)?$/.test(path) ||
      (method !== "GET" && /^\/security\/dataSecurityAndGovernance\/sensitivityLabels(?:\/\{\})?(?:\/sublabels(?:\/\{\})?)?$/.test(path))) {
    return ["tenantdatasecurityandgovernance", "features applicable across the entire tenant", "Tenant-wide data governance configuration"];
  }
}

function modelLimit(source: Source, resources: Evidence["resourcePages"]) {
  if (!resources || !source.path || !source.method) return;
  const { method, version } = source;
  const path = source.path.replace(/\{[\w-]+\}/g, "{}");
  if (method === "GET" && version === "v1.0" &&
      /^\/(?:groups\/\{\}\/)?sites\/\{\}\/termStore(?:s\/\{\})?\/sets$/.test(path)) {
    const page = version + ":resources/termstore-store.md";
    assert(resources.get(page)?.includes("This relationship can only be used to load a specific term set."),
      "review term set collection restrictions");
    return exclude(page, "Stable store.sets supports addressing a specific set only. Keep group-scoped lists separate.");
  }
  const fact = administrativeTarget(path, method) ?? directoryTarget(path, method, version) ?? otherTarget(path, method, version);
  if (!fact) return;
  const [slug, statement, task] = fact;
  const page = version + ":resources/" + slug + ".md";
  assert(resources.get(page)?.includes(statement), "review changed resource evidence " + page);
  return exclude(page, "Outside delegated productivity scope (" + task + ").");
}

function assess(row: Source, input: Evidence, documented: ReadonlySet<string>): Finding {
  const { version, method, path, scopes } = row;
  const metadata = row.kind === "operation" ? input.operationEvidence?.get(row.id) : undefined;
  const page = (slug: string) => version + ":api/" + slug + ".md";
  const pages = (row.kind === "operation" ? row.documentation : [row.documentation]).map(page);
  const linked = /^https:\/\/learn\.microsoft\.com\/graph\/api\/([\w.-]+)\?view=graph-rest-(1\.0|beta)$/.exec(metadata?.url ?? "");
  const hint = linked?.[1] && linked[2] === (version === "beta" ? version : "1.0") ? page(linked[1]) : undefined;
  const denied = (id: string) => input.unsupported?.has(id) && input.pageScopes.get(id)?.length === 0;
  if (!method || !path) return { kind: "pending", reason: "No unambiguous request template to evaluate." };
  const bound = accountDisposition(row, input, documented) ?? operationConflict(row, input, documented);
  if (bound) return bound;
  const generated = generatedMutation(row, input);
  if (generated) return generated;
  const retired = withdrawn(row, metadata);
  if (retired) return retired;
  if (!scopes.length && (!hint || denied(hint))) {
    if (pages.length && pages.every(denied)) {
      return exclude(pages.join(", "), "All matching request pages explicitly deny work or school delegated access.");
    }
    const slug = row.kind === "operation" && method === "GET" && !pages.length && deniedFunctions.get(path);
    if (slug && denied(page(slug))) {
      return exclude(page(slug), "The documented GET function without trailing () explicitly denies work or school delegation.");
    }
  }
  const limit = resourceLimit({ path, version, method }) ?? applicationData(row, input.resourcePages) ??
    administrativeAction(row, input, hint) ?? embeddedAdministration(row, input) ??
    teamState(row, input, documented) ?? teamRecovery(row, input, documented) ??
    templateActivity(row, input, documented) ?? restrictedNavigation(row, input, documented) ??
    pageStream(row, input, documented) ?? statusMutation(row, input, documented) ??
    projectionMutation(row, input, documented) ?? folderStream(row, input, documented) ??
    management(row, input, documented) ?? applicationGrant(row, input) ??
    storeSetCount(row, input) ?? modelLimit(row, input.resourcePages);
  if (limit) return limit;
  if (pages.length) {
    return { kind: "pending", evidence: pages.join(", "), reason: scopes.length
      ? "Check the delegated alternative, target and effects against a reviewed contract."
      : "The exact request lacks an unambiguous work-account permission decision across its references." };
  }
  if (hint && input.pageScopes.has(hint)) {
    return { kind: "pending", evidence: hint, reason: input.pageScopes.get(hint)?.length
      ? "OpenAPI links a delegated candidate, but its documented request differs. Verify the exact target and overload."
      : "A related API page does not establish a work-account decision for this generated request." };
  }
  if (path.endsWith("/$count")) {
    return { kind: "pending", reason: "Verify count support and delegated permission separately from listing the collection." };
  }
  if (row.kind === "operation" && row.grouped.length) {
    return { kind: "pending", reason: "Grouped navigation does not prove equivalent targets or delegated authority for this path." };
  }
  return { kind: "pending", reason: "No matching documented request. Verify delegated support for this specific method and path." };
}

type Operation = Extract<Source, { kind: "operation" }>;

function comparisonKey(row: Operation, digest: string) {
  const segments = row.path.split("/");
  let start = segments.length - 1;
  while (start > 0 && /^[{$]/.test(segments[start] ?? "")) start--;
  const parameters = row.parameters.filter(name => !row.path.includes("{" + name + "}")).sort();
  return JSON.stringify([row.topic, row.version, row.method, segments.slice(start), row.body, parameters, digest]);
}

// Choose a reproducible review order, never a transport preference. Only point
// to a strictly earlier member so that hints cannot form cycles.
function earlier(a: Operation, b: Operation) {
  if (!!a.scopes.length !== !!b.scopes.length) return a.scopes.length > 0;
  if (a.path.length !== b.path.length) return a.path.length < b.path.length;
  return a.id < b.id;
}

function comparisons(input: Evidence, findings: Map<string, Finding>) {
  const index = new Map<string, { source: Operation; key: string }>();
  const route = (source: Operation, path: string) => source.version + " " + source.method + " " + path;
  for (const source of input.sources) {
    if (source.kind !== "operation" || !source.grouped.length || findings.get(source.id)?.kind !== "pending") continue;
    const digest = input.groupSchemas?.get(source.id);
    if (!digest) continue;
    assert(/^[a-f0-9]{64}$/.test(digest), "invalid operation schema digest");
    const name = route(source, source.path);
    assert(!index.has(name), "duplicate grouped route " + name);
    index.set(name, { source, key: comparisonKey(source, digest) });
  }

  for (const { source, key } of index.values()) {
    if (source.documentation.length || source.scopes.length) continue;
    let first = source;
    for (const path of source.grouped) {
      const candidate = index.get(route(source, path));
      if (candidate?.key === key && candidate.source.grouped.includes(source.path) && earlier(candidate.source, first)) {
        first = candidate.source;
      }
    }
    if (first === source) continue;
    const finding = findings.get(source.id);
    assert(finding?.kind === "pending");
    // Cite the exact sibling, preserving any original API-page evidence. The
    // target selectors, authority, projections, preconditions and paging may
    // still differ even when the OpenAPI bodies and responses are identical.
    finding.evidence = finding.evidence ? finding.evidence + ", " + first.id : first.id;
    finding.reason += " Compare the cited reciprocal navigation with matching request body and response definitions.";
  }
}

// Run only on the unresolved subset of the pinned source inventory. This pass
// cannot select a transport, propagate a permission, or merge two routes.
export function eligibility(input: Evidence, inventory: readonly Source[] = input.sources) {
  const findings = new Map<string, Finding>();
  const documented = documentedRequests(input);
  const count = countReview(input, inventory, documented);
  for (const row of input.sources) {
    assert(!findings.has(row.id), "duplicate eligibility source " + row.id);
    const name = row.kind === "operation" ? row.operationId : "api/" + row.documentation + ".md#" + row.request;
    assert((row.version === "v1.0" || row.version === "beta") && row.id === row.version + ":" + name,
      "invalid eligibility version or identity " + row.id);
    const insight = insightDisposition(row, input, documented);
    if (insight) {
      findings.set(row.id, insight);
      continue;
    }
    const decision = assess(row, input, documented);
    findings.set(row.id, decision.kind === "pending" ? count(row) ?? decision : decision);
  }
  if (input.groupSchemas) comparisons(input, findings);
  return Array.from(findings, ([sourceId, finding]) => ({ sourceId, ...finding }));
}

// Checked by the catalog after alternate selection, against all decisions.
export function assertEligibleCounterparts(decisions: readonly { sourceId: string; kind: string; transportId?: string }[]) {
  assertSurvivingTasks(decisions, new Map([
    ...folderTasks, ...grantTasks, ...managementTasks, ...accountTasks, ...teamStateTasks, ...recoveryTasks, ...operationTasks,
  ]));
  assertInsightTasks(decisions);
  assertGovernanceTasks(decisions);
  assertPageTasks(decisions);
  assertStatusReads(decisions);
  assertProjectionTasks(decisions);
}
