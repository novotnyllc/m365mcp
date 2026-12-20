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

export function disposition(source: Source) {
  if (source.topic !== "Cross-workload review" || !source.path || !source.method ||
      (source.version !== "v1.0" && source.version !== "beta")) return;
  const path = source.path.replace(/\{[\w-]*\}/g, "{}");
  // Keep the beta read-only currency relationship in the eligibility review.
  if (source.version === "beta" && source.method !== "GET" &&
      (path === "/solutions/bookingCurrencies" || path === "/solutions/bookingCurrencies/{}")) return;
  const fact = reviewed.get(source.method + " " + path);
  if (!fact) return;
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
  assert.equal(rows.length, 267, "review cross-workload request inventory");
  assert.equal(createHash("sha256").update(JSON.stringify(rows.sort())).digest("hex"),
    "f2a8d3f74925c3425c165317f9239e1a9fdc48fcdd563e415ea064914f7e9bdd", "review cross-workload method, target, model, or scope changes");
}
