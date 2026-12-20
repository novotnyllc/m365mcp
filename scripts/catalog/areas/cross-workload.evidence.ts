import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import type { Evidence, Source } from "../families.ts";

type Fact = { resource: string; statement: string; reason: string };
const reviewed = new Map<string, Fact>();
function add(path: string, methods: string, fact: Fact) {
  for (const method of methods.split(" ")) {
    const key = method + " " + path;
    assert(!reviewed.has(key), "duplicate cross-workload disposition " + key);
    reviewed.set(key, fact);
  }
}
function collection(path: string, fact: Fact) {
  add(path, "GET POST", fact);
  add(path + "/$count", "GET", fact);
  add(path + "/{}", "GET PATCH DELETE", fact);
}

// Bookings scheduling and availability have separate selectors. A booking
// customer record is also distinct from a mailbox contact.
const booking = { resource: "bookingbusiness", statement: "Represents a business in Microsoft Bookings.",
  reason: "Business configuration, publication, customer records, services and staffing belong to Bookings administration." };
for (const path of ["/solutions/bookingBusinesses", "/solutions/bookingbusinesses", "/bookingBusinesses"]) {
  collection(path, booking);
  for (const action of ["publish", "unpublish"]) add(path + "/{}/" + action, "POST", booking);
  for (const [key, resource, statement] of [
    ["customers", "bookingcustomer", "Represents a customer of a bookingBusiness."],
    ["customQuestions", "bookingcustomquestion", "Represents a custom question for a bookingBusiness."],
    ["services", "bookingservice", "a particular service provided by a booking business"],
    ["staffMembers", "bookingstaffmember", "a staff member who provides services in a bookingBusiness"],
  ] as const) collection(path + "/{}/" + key, { ...booking, resource, statement });
}
for (const path of ["/bookingCurrencies", "/solutions/bookingCurrencies"]) {
  collection(path, { ...booking, resource: "bookingcurrency", statement: "monetary currency supported by a bookingBusiness" });
}

for (const root of ["/me", "/users/{}"]) {
  const approval = { resource: "approval", statement: "accessPackageAssignmentRequest",
    reason: "Entra entitlement, consent and privileged-role approvals are identity governance operations." };
  const path = root + "/approvals";
  collection(path, approval);
  collection(path + "/{}/steps", { ...approval, resource: "approvalstep", statement: "entitlement management and PIM" });
}
const provision = { resource: "approvalsolution", statement: "provisioning status of the approval solution for a tenant",
  reason: "Provisioning the tenant approval service and monitoring its deployment are tenant administration." };
add("/solutions/approval", "GET PATCH DELETE", provision);
add("/solutions/approval/provision", "POST", provision);

for (const root of ["", "/me", "/users/{}"]) {
  const path = root + "/informationProtection/threatAssessmentRequests";
  const assessment = { resource: "threatassessmentrequest", statement: "represent a threat assessment request item",
    reason: "Threat assessment requests and their analysis results belong to security investigation, separate from reading or filing mail." };
  collection(path, assessment);
  collection(path + "/{}/results", { ...assessment, resource: "threatassessmentresult", statement: "a threat assessment result item" });
}
for (const key of ["emailThreats", "fileThreats", "urlThreats"]) {
  collection("/threatSubmission/" + key, { resource: "security-threatsubmission", statement: "threats to Microsoft Defender",
    reason: "Submitting and inspecting Defender threat reports belongs to security investigation." });
}
const tenant = "/security/dataSecurityAndGovernance";
const governance = { resource: "tenantdatasecurityandgovernance", statement: "governance features applicable across the entire tenant",
  reason: "This selector addresses tenant-wide Purview policies, separate from delegated access to a user's content." };
collection(tenant + "/policyFiles", governance);
add(tenant + "/protectionScopes/compute", "POST", { ...governance, resource: "tenantprotectionscopecontainer",
  statement: "Microsoft Purview protection scope computation actions" });
for (const path of [tenant + "/sensitivityLabels", tenant + "/sensitivityLabels/{}/sublabels"]) {
  add(path, "GET", governance);
  for (const suffix of ["/$count", "/{}", "/{}/rights"]) add(path + suffix, "GET", governance);
}

const catalog = { resource: "teamsapp", statement: "an app in the Microsoft Teams app catalog",
  reason: "Teams application catalog and package inventory is separate from the user's teams, channels and conversations." };
for (const suffix of ["", "/{}", "/$count"]) {
  add("/appCatalogs/teamsApps" + suffix, "GET", catalog);
  add("/appCatalogs/teamsApps/{}/appDefinitions" + suffix, "GET",
    { ...catalog, resource: "teamsappdefinition", statement: "one version of a teamsApp" });
}

// Microsoft explicitly retired the used and shared feeds. Keep trending
// and the files behind those relationships separate from these feed reads.
for (const root of ["/me", "/users/{}"]) {
  for (const feed of ["used", "shared"]) {
    for (const tail of ["", "/$count", "/{}", "/{}/resource"]) {
      add(root + "/insights/" + feed + tail, "GET", { resource: "insights-" + feed,
        statement: "This API is deprecated and will stop returning data after November 2026.",
        reason: "Microsoft ended data returns from this calculated insights feed after November 2026." });
    }
  }
}
for (const root of ["/connections/{}", "/external/connections/{}"]) {
  for (const tail of ["/$count", "/{}", "/{}/performedBy"]) {
    add(root + "/items/{}/activities" + tail, "GET", { resource: "externalconnectors-externalitem",
      statement: "Returns a list of activities performed on the item. Write-only.",
      reason: "Navigating to a connector activity requires reading an explicitly write-only relationship." });
  }
}
const command = { resource: "command", statement: "Set of commands sent to a device.",
  reason: "Sending or monitoring device commands is device management." };
collection("/commands", command);
add("/commands/{}/responsepayload", "GET", command);
for (const resource of ["group", "user"]) {
  const root = "/" + resource + "s";
  for (const suffix of ["/delta", "/delta()", "/$count"]) {
    add(root + suffix, "GET", { resource, statement: "../api/" + resource + "-delta.md",
      reason: "Tenant directory population counts and synchronization feeds are directory inventory." });
  }
  add(root + (resource === "user" ? "(userPrincipalName='{}')" : "(uniqueName='{}')"), "DELETE", {
    resource, statement: "../api/" + resource + "-delete.md",
    reason: "Deleting a directory principal by alternate key is directory administration." });
  add(root + "/getAvailableExtensionProperties", "POST", { resource: "directoryobject",
    statement: "directoryobject-getavailableextensionproperties.md", reason: "Enumerates directory schema extension definitions." });
  add(root + "/validateProperties", "POST", { resource: "directoryobject",
    statement: "directoryobject-validateproperties.md", reason: "Checks tenant naming policy for directory group provisioning." });
}
add("/groups/{}/validateProperties", "POST", { resource: "group", statement: "group-validateproperties.md",
  reason: "Checks group naming policy for directory provisioning." });
collection("/groups/{}/settings", { resource: "groupsetting", statement: "tenant-wide and object-specific restrictions",
  reason: "Configures directory policy restrictions on a group, separate from group membership." });

const warning = "call-delegation-deprecation](../../includes/call-delegation-deprecation.md)";
export function callDelegationNotice(body: string) {
  assert(body.includes("The call delegation APIs in Microsoft Graph beta are deprecated and will stop returning data on December 31, 2026.") &&
    body.includes("Don't use these APIs in new applications.") && body.includes("Get-CsUserCallingSettings") &&
    body.includes("isn't a drop-in replacement for applications that require a Microsoft Graph REST API"),
  "review call delegation service guidance");
}
const calls = { resource: "usercloudcommunication", statement: warning,
  reason: "Microsoft advises against new Graph beta call delegation integrations before the December 31, 2026 cutoff. Get-CsUserCallingSettings is an administrative PowerShell alternative only." };
for (const root of ["/me/communications", "/users/{}/communications"]) {
  add(root, "GET PATCH DELETE", calls);
  add(root + "/callSettings", "GET PATCH DELETE", { ...calls, resource: "callsettings" });
  for (const relation of ["delegates", "delegators"]) {
    collection(root + "/callSettings/" + relation, { ...calls, resource: "delegationsettings" });
  }
}

const app = "/appCatalogs/teamsApps/{}/appDefinitions/{}";
add(app + "/bot", "GET", { ...catalog, resource: "teamsappdefinition", statement: "bot specified in the Teams app manifest" });
for (const color of ["colorIcon", "outlineIcon"]) {
  for (const tail of ["", "/hostedContent", "/hostedContent/", "/hostedContent/$value"]) {
    add(app + "/" + color + tail, "GET", { ...catalog, resource: "teamsappicon", statement: "an icon associated with an app on Microsoft Teams" });
  }
}
for (const tail of ["", "/$count", "/{}"]) {
  add(app + "/dashboardCards" + tail, "GET", { ...catalog, resource: "teamsappdashboardcarddefinition",
    statement: "dashboard cards details of a teamsApp" });
}
// The collection GET already has a separate exclusion on the pinned API page.
collection("/businessFlowTemplates", { resource: "businessflowtemplate", statement: "Microsoft Entra access reviews feature",
  reason: "These templates configure Microsoft Entra access reviews." });
reviewed.delete("GET /businessFlowTemplates");
const windows = { resource: "windowssetting", statement: "settings from the Windows operating system",
  reason: "Managing Windows operating system preferences is device configuration." };
add("/users/{}@{}/settings/windows", "GET DELETE", windows);
for (const tail of ["/{}", "/{}/instances", "/{}/instances/{}"]) add("/users/{}@{}/settings/windows" + tail, "GET", windows);
add("/me/print/recentPrinterShares", "GET", { resource: "print", statement: "Universal Print subscription",
  reason: "Universal Print discovery targets printer shares, separate from file and document sharing." });

export function disposition(source: Source) {
  if (source.topic !== "Cross-workload review" || !source.path || !source.method ||
      (source.version !== "v1.0" && source.version !== "beta")) return;
  const path = source.path.replace(/\{[\w-]*\}/g, "{}");
  // Keep the beta read-only currency relationship in the eligibility review.
  if (source.version === "beta" && source.method !== "GET" &&
      (path === "/solutions/bookingCurrencies" || path === "/solutions/bookingCurrencies/{}")) return;
  const fact = reviewed.get(source.method + " " + path);
  if (!fact || (fact.statement === warning && source.version !== "beta")) return;
  if (source.version === "beta" && fact.resource === "groupsetting") {
    if (path === "/groups/{}/settings/{}") return; // Existing API-page exclusion.
    return { ...fact, resource: "directorysetting", statement: "available directorySettingTemplates",
      evidence: "https://learn.microsoft.com/en-us/graph/api/resources/directorysetting?view=graph-rest-beta" };
  }
  return { ...fact, evidence: "https://learn.microsoft.com/en-us/graph/api/resources/" + fact.resource +
    "?view=graph-rest-" + (source.version === "v1.0" ? "1.0" : "beta") };
}

export function assertEvidence({ sources, resourcePages, models }: Evidence) {
  const rows: string[] = [];
  for (const source of sources) {
    const fact = disposition(source);
    if (!fact) continue;
    const key = source.version + ":resources/" + fact.resource + ".md";
    assert(resourcePages?.get(key)?.includes(fact.statement), "review resource evidence " + key);
    const model = models?.get(source.id);
    if (source.kind === "operation") assert(model, "missing schema evidence " + source.id);
    rows.push(JSON.stringify([source.id, source.version, source.method, source.path, source.documentation, source.scopes,
      model?.request, model?.response, model?.collection, model?.target, model?.parent, key]));
  }
  assert.equal(rows.length, 412, "review cross-workload request inventory");
  assert.equal(createHash("sha256").update(JSON.stringify(rows.sort())).digest("hex"),
    "68079b57c23e3dbb348a9d97be798bacfe7577488e8f18fc5c90cc3433e6ff37", "review cross-workload method, target, model, or scope changes");
}
