import assert from "node:assert/strict";
import { test } from "node:test";
import { classify, type Source } from "../families.ts";
import { area, assertEvidence, resolutions } from "./cross-workload-review.ts";

function family(method: string, path: string, documentation: string[] = []) {
  const source: Source = {
    id: path, topic: area.topic, version: "v1.0", subgroup: "fixture", scopes: [],
    kind: "operation", method, path, operationId: "test", documentation,
    selector: path.split("/")[1] ?? "", grouped: [], parameters: [], body: false, unusual: false,
  };
  return classify(area, source);
}

test("search is a read, separate from tenant answer edits and Copilot", () => {
  const search = family("POST", "/search/query", ["search-query"]);
  assert.equal(search?.effect, "read");
  assert.notEqual(search?.status, "excluded");
  assert.notEqual(search?.target, family("POST", "/copilot/search")?.target);
  assert.equal(family("POST", "/search/bookmarks", ["search-searchentity-post-bookmarks"])?.status, "excluded");
  assert.equal(family("GET", "/search/query"), undefined);
  assert.equal(family("POST", "/search/query/anything"), undefined);
});

test("membership, sharing and notification actions preserve the target and consequence", () => {
  assert.notEqual(family("GET", "/me/memberOf")?.target, family("GET", "/users/{id}/memberOf")?.target);
  assert.notEqual(family("GET", "/users")?.target, family("GET", "/users/{id}")?.target);
  assert.equal(family("POST", "/me/checkMemberGroups")?.effect, "read");
  assert.equal(family("POST", "/groups/{id}/members/$ref")?.effect, "add membership");
  assert.equal(family("DELETE", "/groups/{id}/members/{id}/$ref")?.effect, "remove membership");
  assert.equal(family("POST", "/groups/{id}/subscribeByMail")?.effect, "delivery preference");
  assert.equal(family("POST", "/me/notifications")?.effect, "notify");
  assert.equal(family("POST", "/me/communications/callSettings/delegates")?.effect, "share");
  assert.equal(family("DELETE", "/me/activities/{id}")?.effect, "destructive");
});

test("missing evidence leaves calls pending and unknown services or actions unmatched", () => {
  assert.notEqual(family("POST", "/communications/calls")?.status, "excluded");
  assert.equal(family("POST", "/communications/calls", ["application-post-calls"])?.status, "excluded");
  assert.equal(family("GET", "/communications/getAllOnlineMeetingMessages()")?.status, undefined);
  assert.equal(family("GET", "/unreviewed"), undefined);
  assert.equal(family("GET", "/me/newWorkload"), undefined);
  assert.equal(family("POST", "/me/activities/{id}/unreviewed"), undefined);
});

test("only the exact email lookup is selected on the users collection", () => {
  const lookup = resolutions.filter(row => row.sourceId.endsWith(":users.user.ListUser"));
  assert.equal(lookup.length, 2);
  for (const proof of lookup) {
    assert(proof.kind === "selected" || proof.kind === "alternate");
    assert.equal(proof.scope, "User.ReadBasic.All");
    assert.equal(proof.path, "/users");
    assert.equal(proof.authority, "people.directory.lookup");
    assert.deepEqual(JSON.parse(proof.projection), { displayName: { nullable: "string" }, mail: "string" });
    const policy = JSON.parse(proof.preconditions);
    assert.deepEqual(policy.args, { email: "smtp" });
    assert.deepEqual(policy.filter, { field: "mail", op: "eq", arg: "email" });
  }
});

test("Bookings administration leaves scheduling and staff availability for independent review", () => {
  const base = "/solutions/bookingBusinesses/{bookingBusiness-id}";
  for (const [method, tail] of [["GET", "/staffMembers"], ["POST", "/customQuestions"],
    ["PATCH", "/services/{id}"], ["DELETE", "/customers/{id}"], ["POST", "/publish"]] as const) {
    assert.equal(family(method, base + tail)?.status, "excluded");
  }
  for (const [method, tail] of [["GET", "/calendarView"], ["POST", "/appointments"],
    ["GET", "/appointments/{id}"], ["POST", "/getStaffAvailability"], ["GET", "/publish"]] as const) {
    assert.notEqual(family(method, base + tail)?.status, "excluded");
  }
});

test("tenant policy, app inventory and threat reports retain narrow resource boundaries", () => {
  for (const [path, page] of [
    ["/security/dataSecurityAndGovernance/sensitivityLabels", "tenantdatasecurityandgovernance"],
    ["/users/{id}/informationProtection/threatAssessmentRequests/{id}/results", "threatassessmentresult"],
    ["/appCatalogs/teamsApps/{id}/appDefinitions", "teamsappdefinition"],
  ] as const) {
    const row = family("GET", path);
    assert(row?.status === "excluded" && row.evidence.endsWith("/" + page + "?view=graph-rest-1.0"));
  }
  for (const path of ["/me/dataSecurityAndGovernance/sensitivityLabels", "/me/memberOf", "/me/insights/trending",
    "/groups/{id}/members", "/solutions/approval/approvalItems", "/security/dataSecurityAndGovernance/sensitivityLabels/{id}/custom"]) {
    assert.notEqual(family("GET", path)?.status, "excluded");
  }
});

test("resource text, same-version models and the full method inventory are required for exclusions", () => {
  const source: Source = { topic: area.topic, version: "beta", subgroup: "business", scopes: [],
    id: "beta:bookingBusinesses.GetServices", operationId: "bookingBusinesses.GetServices", kind: "operation",
    method: "GET", path: "/bookingBusinesses/{id}/services/{id}", selector: "bookingBusinesses",
    documentation: [], grouped: [], parameters: [], body: false, unusual: false };
  const input = { sources: [source], pageScopes: new Map() };
  assert.throws(() => assertEvidence(input), /review resource evidence/);
  const resourcePages = new Map([["beta:resources/bookingservice.md", "a particular service provided by a booking business"]]);
  assert.throws(() => assertEvidence({ ...input, resourcePages }), /missing schema evidence/);
  const models = new Map([[source.id, { target: "microsoft.graph.bookingService" }]]);
  assert.throws(() => assertEvidence({ ...input, resourcePages, models }), /review cross-workload request inventory/);
});

test("conflicting feed notices require separate review from write-only connector activity", () => {
  for (const root of ["/me", "/users/{user-id}"]) {
    for (const feed of ["shared", "used"]) {
      const collection = root + "/insights/" + feed;
      assert.notEqual(family("GET", collection + "/{id}/resource")?.status, "excluded");
      assert.notEqual(family("POST", collection)?.status, "excluded");
    }
    assert.notEqual(family("GET", root + "/insights/trending")?.status, "excluded");
  }
  const item = "/external/connections/{connection-id}/items/{item-id}";
  assert.equal(family("GET", item + "/activities/{id}/performedBy")?.status, "excluded");
  assert.notEqual(family("GET", item)?.status, "excluded");
});

test("directory inventory and provisioning preserve bounded lookups and memberships", () => {
  for (const path of ["/users/delta", "/groups/delta()", "/users/$count", "/groups/{id}/settings"]) {
    assert.equal(family("GET", path)?.status, "excluded");
  }
  assert.equal(family("DELETE", "/users(userPrincipalName='{userPrincipalName}')")?.status, "excluded");
  for (const path of ["/groups", "/users", "/me/memberOf", "/users/{id}/memberOf", "/me/settings"]) {
    assert.notEqual(family("GET", path)?.status, "excluded");
  }
});

test("the call delegation warning is beta-only and does not retire Teams calls or calendar delegates", async () => {
  const { callDelegationNotice } = await import("./cross-workload.evidence.ts");
  const body = "The call delegation APIs in Microsoft Graph beta are deprecated and will stop returning data on December 31, 2026. " +
    "Don't use these APIs in new applications. Get-CsUserCallingSettings isn't a drop-in replacement for applications that require a Microsoft Graph REST API.";
  callDelegationNotice(body);
  for (const text of ["December 31, 2026", "Don't use", "Get-CsUserCallingSettings", "isn't a drop-in replacement"]) {
    assert.throws(() => callDelegationNotice(body.replace(text, "")));
  }
  const path = "/me/communications/callSettings/delegates";
  const row: Source = { topic: area.topic, kind: "operation", id: "beta:me.communications.callSettings.ListDelegates",
    version: "beta", selector: "me", method: "GET", path, subgroup: "communications", scopes: ["CallDelegation.Read"],
    operationId: "me.communications.callSettings.ListDelegates", grouped: [], unusual: false, body: false,
    documentation: ["callsettings-list-delegates"], parameters: [] };
  assert.equal(classify(area, row)?.status, "excluded");
  assert.notEqual(family("GET", path)?.status, "excluded");
  for (const other of ["/communications/calls", "/me/calendar/calendarPermissions", "/me/communications/newService"]) {
    assert.notEqual(classify(area, { ...row, path: other })?.status, "excluded");
  }
});
