// Keys are exact navigation properties in the pinned Graph paths, never operationId substrings.
const families: [string, string, string][] = [
  ["Identity governance", "Access reviews, role assignment and authentication policy administration",
    "identityGovernance roleManagement identity privilegedAccess identityProtection trustFramework accessReviews accessReviewDecisions privilegedRoleAssignments privilegedApproval privilegedRoleAssignmentRequests privilegedRoles privilegedSignupStatus privilegedOperationEvents governanceRoleAssignmentRequests governanceRoleAssignments governanceRoleSettings governanceRoleDefinitions governanceSubjects governanceResources riskDetections riskyUsers authenticationMethodDevices authenticationMethodsPolicy authenticationMethodConfigurations identityProviders certificateAuthorities certificateBasedAuthConfiguration"],
  ["Tenant configuration", "Organization, subscription, network and domain administration",
    "admin policies tenantRelationships backupRestore administrativeUnits domains domainDnsRecords organization subscribedSkus onPremisesPublishingProfiles networkAccess networkAccessRoot allowedDataLocations mobilityManagementPolicies filteringPolicies contracts"],
  ["Directory administration", "Directory management and generic object inventory, outside user-context colleague lookup",
    "directory directoryRoles directoryObjects directoryRoleTemplates directorySettingTemplates groupLifecyclePolicies groupSettings groupSettingTemplates scopedRoleMemberships invitations"],
  ["Application administration", "Application registration, enterprise principals and consent grants",
    "applications servicePrincipals applicationTemplates permissionGrants oauth2PermissionGrants"],
  ["Endpoint management", "Device enrollment, software deployment and fleet controls",
    "devices deviceManagement deviceAppManagement"],
  ["Compliance and reporting", "Tenant-wide compliance, reports and audit data",
    "reports auditLogs compliance privacy dataPolicyOperations messageTraces"],
  ["Other workloads", "Education, finance and print service operations are outside the productivity groups",
    "education financials print"],
];

const workloadAdmin = new Set([
  "solutions/backupRestore", "solutions/migrations", "copilot/costManagement", "copilot/admin",
  "security/threatIntelligence", "security/cases", "security/attackSimulation", "security/identities",
  "security/caseManagement", "security/subjectRightsRequests", "security/securityCopilot",
  "security/partner", "security/threatSubmission", "security/incidents", "security/auditLog",
  "security/alerts", "security/alerts_v2", "security/tiIndicators", "security/incidentTasks",
]);

const administration = new Map([
  ["teamwork/devices", "Teams device fleet management"],
  ["teamwork/teamsAppSettings", "Organization-wide Teams app configuration"],
  ["external/authorizationSystems", "Cloud authorization system inventory"],
  ["external/industryData", "Industry data connector provisioning"],
  ["security/labels", "Tenant retention labels and records management file plans"],
  ["security/secureScores", "Organization security posture reporting"],
  ["security/secureScoreControlProfiles", "Organization security score controls"],
  ["copilot/reports", "Organization-wide Copilot usage reporting"],
]);

const accountAdmin = new Set([
  "authentication", "managedDevices", "pendingAccessReviewInstances", "devices", "cloudPCs",
  "ownedDevices", "registeredDevices", "appConsentRequestsForApproval", "appRoleAssignments",
  "permissionGrants", "deviceEnrollmentConfigurations", "licenseDetails", "mobileAppTroubleshootingEvents",
  "deviceManagementTroubleshootingEvents", "managedAppRegistrations", "assignLicense", "changePassword",
  "revokeSignInSessions", "invalidateAllRefreshTokens", "reprocessLicenseAssignment",
]);

const topics: [string, string][] = [
  ["Excel", "workbook"],
  ["OneNote", "onenote"],
  ["Tasks", "todo planner"],
  ["Meetings", "onlineMeetings onlineMeetingConversations adhocCalls virtualEvents callRecords"],
  ["Files", "drive drives shares fileStorage"],
  ["SharePoint", "sites followedSites sharePoint termStore"],
  ["Teams", "teams team joinedTeams teamwork chats presence presences teamTemplateDefinition teamsTemplates"],
  ["Calendar", "calendar calendars calendarGroups events calendarView findMeetingTimes reminderView findRooms findRoomLists places findMeetingLocations"],
  ["People", "contactFolders contactfolders contacts people photos photo manager directReports transitiveReports profile"],
  ["Mail", "mailFolders messages sendMail getMailTips inferenceClassification mailboxSettings conversations threads translateExchangeIds notes outlook"],
];

function segments(path: string) {
  return path.slice(1).split("/").map(segment => segment.split("(")[0] ?? "");
}

export function scope(path: string) {
  const parts = segments(path);
  const root = parts[0] ?? "";
  const account = root === "me" || root === "users" || root === "groups";
  const identifier = parts[1] ?? "";
  const byId = /^\{[^/]*\}$|^[a-f0-9]{8}-(?:[a-f0-9]{4}-){3}[a-f0-9]{12}$/i.test(identifier);
  const selector = account && root !== "me" && byId ? 2 : 1;
  const navigation = parts.slice(selector).filter(p => !p.startsWith("{"));
  const first = parts[selector] ?? "";
  for (const [topic, reason, roots] of families) {
    if (roots.toLowerCase().split(" ").includes(root.toLowerCase())) return { topic, subgroup: root, reason };
  }
  const family = root + "/" + first;
  const justification = administration.get(family);
  if (justification) return { topic: "Workload administration", subgroup: family, reason: justification };
  if (workloadAdmin.has(family)) {
    return { topic: "Workload administration", subgroup: family, reason: "Tenant recovery, migration, billing or security operations" };
  }
  if (account && accountAdmin.has(first)) {
    return { topic: "Account administration", subgroup: first, reason: "Device, credential, role or license management" };
  }
  // A nested planner or mailbox path can refer to a template or a different service.
  if (root === "teamTemplateDefinition" || family === "teamwork/deletedTeams") {
    return { topic: "Teams", subgroup: root === "teamwork" ? first : root };
  }
  if (family === "copilot/conversations" || root === "messageRecipients" ||
      root === "employeeExperience" || first === "employeeExperience" ||
      root === "bookingBusinesses" || family.toLowerCase() === "solutions/bookingbusinesses") {
    return { topic: "Cross-workload review", subgroup: account ? first : root };
  }
  if (family === "communications/getPresencesByUserId") return { topic: "Teams", subgroup: "presence" };
  if (account && first === "tasks") return { topic: "Tasks", subgroup: "tasks" };
  if (account && first === "distributionLists") return { topic: "People", subgroup: first };
  if (account && first === "settings" && navigation[1] === "workHoursAndLocations") {
    return { topic: "Calendar", subgroup: "workHoursAndLocations" };
  }
  // Use the owning workload before interpreting overloaded nouns like messages and attachments.
  const resources = account ? navigation : [root, ...navigation];
  for (const [topic, names] of topics) {
    const subgroup = resources.find(p => names.split(" ").includes(p));
    if (!subgroup) continue;
    if (subgroup === "notes") return { topic: "Mail", subgroup: "Outlook Notes" };
    const detail = navigation.at(-1);
    return { topic, subgroup: detail && detail !== subgroup ? subgroup + "/" + detail : subgroup };
  }
  return { topic: "Cross-workload review", subgroup: [root, first].filter(Boolean).join("/") };
}
