import assert from "node:assert/strict";
import test from "node:test";
import { eligibility } from "./eligibility.ts";
import { verifyRoutes } from "./eligibility-routes.ts";
import { createHash } from "node:crypto";
import { documentationSource, type Source } from "./families.ts";

function operation(path: string, method = "GET", version = "v1.0"): Extract<Source, { kind: "operation" }> {
  return {
    id: version + ":operation", kind: "operation", version, operationId: "operation", method, path,
    topic: "Tasks", subgroup: "lists", documentation: [], grouped: [], scopes: [],
    selector: "me", unusual: false, parameters: [], body: false,
  };
}

function result(source: Source, options: Partial<Parameters<typeof eligibility>[0]> = {}) {
  const [decision] = eligibility({ pageScopes: new Map(), ...options, sources: [source] });
  assert(decision && decision.sourceId === source.id && decision.reason);
  if (decision.kind === "excluded") assert(decision.evidence);
  return decision;
}

test("only unanimous explicit work account denials on the exact version exclude a request", () => {
  const page = "beta:api/plan-get.md";
  const input = { pageScopes: new Map([[page, []]]), unsupported: new Set([page]) };
  const doc = documentationSource("beta", "plan-get", [], {
    topic: "Tasks", subgroup: "plans", request: "GET /planner/plans_v2/{}",
  });
  assert(doc.kind === "documentation");
  const row = { ...operation("/planner/plans_v2/{plan-id}", "GET", "beta"), documentation: ["plan-get"] };
  const decisions = eligibility({ ...input, sources: [doc, row] });
  assert.deepEqual(decisions.map(d => [d.sourceId, d.kind, d.evidence]), [
    [doc.id, "excluded", page], [row.id, "excluded", page],
  ]);
  assert.equal(result(row, { pageScopes: input.pageScopes }).kind, "pending");
  assert.equal(result(row, { unsupported: input.unsupported }).kind, "pending");
  assert.equal(result(row, { ...input, pageScopes: new Map([[page, ["Tasks.Read"]]]) }).kind, "pending");
  assert.equal(result({ ...row, scopes: ["Tasks.Read"] }, input).kind, "pending");
  assert.equal(result({ ...row, documentation: ["plan-get", "other"] }, input).kind, "pending");
  assert.equal(result({ ...row, version: "v1.0", id: "v1.0:operation" }, input).kind, "pending");
  assert.equal(result({ ...doc, method: null, path: null }, input).kind, "pending");
  assert.throws(() => eligibility({ ...input, sources: [doc, doc] }), /duplicate/);
  assert.throws(() => result({ ...row, version: "v1.0" }), /version/);
});

test("a metadata link, grouped path or missing documentation never establishes eligibility or exclusion", () => {
  const page = "v1.0:api/channel-getallmessages.md";
  const row = operation("/teams/{team-id}/channels/getAllMessages()");
  const input = {
    pageScopes: new Map([[page, []]]), unsupported: new Set([page]),
    operationEvidence: new Map([[row.id, { url: "https://learn.microsoft.com/graph/api/channel-getallmessages?view=graph-rest-1.0" }]]),
  };
  assert.equal(result(row, input).kind, "excluded");
  assert.equal(result(row).kind, "pending");
  assert.equal(result({ ...row, method: "POST" }, input).kind, "pending");
  assert.equal(result({ ...row, path: row.path + "/delta()" }, input).kind, "pending");
  assert.equal(result({ ...row, path: "/groups/{group-id}/team/channels/getAllMessages()", grouped: [row.path] }, input).kind, "pending");
  const candidate = result(row, { ...input, pageScopes: new Map([[page, ["ChannelMessage.Read.All"]]]) });
  assert.equal(candidate.kind, "pending");
  assert.equal(candidate.evidence, page);
  for (const url of [
    "https://learn.microsoft.com/graph/api/channel-getallmessages?view=graph-rest-beta",
    "https://other.invalid/graph/api/channel-getallmessages?view=graph-rest-1.0",
  ]) {
    assert.equal(result(operation("/me/chats"), { ...input, operationEvidence: new Map([[row.id, { url }]]) }).evidence, undefined);
  }
});

test("explicit collection restrictions preserve item, count, binary content and nested list review", () => {
  for (const [collection, allowed] of [
    ["/drives/{drive-id}/items/{driveItem-id}/workbook/operations", "/{workbookOperation-id}"],
    ["/me/onenote/operations", "/{onenoteOperation-id}"],
    ["/groups/{group-id}/sites/{site-id}/onenote/resources", "/{onenoteResource-id}/content"],
    ["/shares/{sharedDriveItem-id}/items", "/{driveItem-id}"],
    ["/sites/{site-id}/items", "/{baseItem-id}"],
    ["/external/connections/{externalConnection-id}/items/{externalItem-id}/activities", "/$count"],
  ] as const) {
    assert.equal(result(operation(collection)).kind, "excluded");
    assert.equal(result(operation(collection + allowed)).kind, "pending");
    assert.equal(result(operation(collection + "/$count")).kind, "pending");
    assert.equal(result(operation(collection, "POST")).kind, "pending");
  }
  for (const version of ["v1.0", "beta"]) {
    const row = operation("/me/onenote/resources/{onenoteResource-id}", "GET", version);
    const decision = result(row);
    assert.equal(decision.kind, "excluded");
    assert.equal(decision.evidence, version + ":resources/" + (version === "beta" ? "onenoteresource" : "resource") + ".md");
    assert.equal(result({ ...row, path: row.path + "/content" }).kind, "pending");
  }
  assert.equal(result(operation("/sites/{site-id}/lists/{list-id}/items")).kind, "pending");
});

test("group calendar and beta Planner restrictions stay within their exact actions", () => {
  for (const action of ["accept", "snoozeReminder", "attachments", "attachments/createUploadSession"]) {
    const suffix = "/events/{event-id}/" + action;
    assert.equal(result(operation("/groups/{group-id}/calendar" + suffix, "POST")).kind, "excluded");
    assert.equal(result(operation("/me/calendar" + suffix, "POST")).kind, "pending");
    assert.equal(result(operation("/groups/{group-id}" + suffix)).kind, "pending");
  }
  assert.equal(result(operation("/planner/goals", "POST", "beta")).kind, "excluded");
  assert.equal(result(operation("/planner/goals/{plannerGoal-id}/tasks", "GET", "beta")).kind, "excluded");
  assert.equal(result(operation("/planner/goals", "GET", "beta")).kind, "pending");
  assert.equal(result(operation("/planner/goals", "POST")).kind, "pending");
  assert.equal(result(operation("/planner/plans_v2/{plan-id}/goals", "POST", "beta")).kind, "pending");
});

test("target exclusions keep adjacent productivity routes pending", () => {
  for (const path of ["/communications/calls", "/communications/callRecords", "/agreements", "/security/rules",
    "/groups/{group-id}/membersWithLicenseErrors", "/external/connections/{externalConnection-id}/schema"]) {
    assert.equal(result(operation(path)).kind, "excluded");
  }
  for (const path of ["/communications/onlineMeetings", "/me/adhocCalls", "/communications/callRecordings",
    "/groups/{group-id}/members", "/search/query", "/external/connections/{externalConnection-id}/items",
    "/users/{user-id}/settings", "/me/onenote", "/teams/{team-id}/schedule", "/teamwork/teamTemplates"]) {
    assert.equal(result(operation(path)).kind, "pending");
  }
  assert.equal(result(operation("/me/onPremisesSyncBehavior")).kind, "pending");
  assert.equal(result(operation("/me/onPremisesSyncBehavior", "GET", "beta")).kind, "excluded");
});

test("withdrawal requires the exact beta operation, bulletin, date and explicit statement", () => {
  const row = operation("/me/notifications", "GET", "beta");
  const notice = {
    retirement: "2023-03/Notification_Deprecation", removalDate: "2023-03-20",
    description: "The Graph Notification API is deprecated and will stop returning data on March 20, 2023.",
  };
  const operationEvidence = new Map([[row.id, notice]]);
  assert.equal(result(row, { operationEvidence }).kind, "excluded");
  assert.equal(result({ ...row, path: "/me/todo/lists" }, { operationEvidence }).kind, "pending");
  for (const change of [{ retirement: "private preview" }, { removalDate: "2028-01-01" }, { description: "Deprecated" }]) {
    assert.equal(result(row, { operationEvidence: new Map([[row.id, { ...notice, ...change }]]) }).kind, "pending");
  }
});

test("Intune administration follows versioned method evidence and leaves user lookups alone", () => {
  const metadata = operation("/me/exportDeviceAndAppManagementData(skip={skip},top={top})");
  assert.equal(result(metadata).evidence, "v1.0:resources/intune-onboarding-user.md");
  const doc = documentationSource("beta", "intune-shared-user-getmanageddeviceswithappfailures", [], {
    topic: "Cross-workload review", subgroup: "users", request: "GET /users/{}/getManagedDevicesWithAppFailures",
  });
  assert.equal(result(doc).evidence, "beta:resources/intune-troubleshooting-user.md");
  assert.equal(result(operation("/users/{user-id}/wipeAndBlockManagedApps", "POST", "beta")).kind, "excluded");
  for (const path of ["/me/wipeAndBlockManagedApps", "/me/exportDeviceAndAppManagementData(other={other})",
    "/users/{user-id}/getManagedAppPolicies()/tasks", "/users/{user-id}", "/me"]) {
    assert.equal(result(operation(path)).kind, "pending");
  }
});

test("typed directory targets preserve user lookup and require same-version resource evidence", () => {
  const path = "/groups/{group-id}/members/graph.";
  const source = operation(path + "servicePrincipal/$count");
  const page = "v1.0:resources/serviceprincipal.md";
  const statement = "Represents an instance of an application in a directory.";
  const resourcePages = new Map([[page, statement]]);
  assert.equal(result(source, { resourcePages }).evidence, page);
  assert.equal(result(source).kind, "pending");
  for (const suffix of ["user", "group", "servicePrincipal/contacts", "servicePrincipalOther"]) {
    assert.equal(result(operation(path + suffix), { resourcePages }).kind, "pending");
  }
  assert.throws(() => result(source, { resourcePages: new Map([[page, "changed"]]) }), /resource evidence/);
  resourcePages.delete(page);
  resourcePages.set("beta:resources/serviceprincipal.md", statement);
  assert.throws(() => result(source, { resourcePages }), /resource evidence/);
});

test("directory provisioning errors do not exclude item authors or their mailbox settings", () => {
  const path = "/drives/{drive-id}/items/{driveItem-id}/createdByUser";
  const page = "beta:resources/serviceprovisioningerror.md";
  const resourcePages = new Map([[page, "An abstract base type for service provisioning errors."]]);
  for (const suffix of ["", "/mailboxSettings", "/serviceProvisioningErrors/subscriptions"]) {
    assert.equal(result(operation(path + suffix, "GET", "beta"), { resourcePages }).kind, "pending");
  }
  for (const suffix of ["/serviceProvisioningErrors", "/serviceProvisioningErrors/$count"]) {
    assert.equal(result(operation(path + suffix, "GET", "beta"), { resourcePages }).evidence, page);
  }
});

test("workload boundaries distinguish app history and catalogs from personal workflows", () => {
  const resourcePages = new Map([
    ["v1.0:resources/projectrome-activity.md", "a single activity within an app"],
    ["v1.0:resources/teamsapp.md", "an app in the Microsoft Teams app catalog"],
    ["v1.0:resources/learningcourseactivity.md", "activities that are part of an employee learning course"],
  ]);
  for (const path of ["/me/activities/{userActivity-id}/historyItems", "/me/employeeExperience/learningCourseActivities"]) {
    assert.equal(result(operation(path), { resourcePages }).kind, "excluded");
  }
  assert.equal(result(operation("/appCatalogs/teamsApps", "POST"), { resourcePages }).kind, "excluded");
  for (const path of ["/planner/plans/{plan-id}/historyItems", "/me/approvals", "/me/settings/workHoursAndLocations",
    "/appCatalogs/teamsApps", "/teams/{team-id}/installedApps", "/employeeExperience/communities/{community-id}/group",
    "/solutions/bookingBusinesses/{bookingBusiness-id}/appointments", "/drives/{drive-id}/items/{driveItem-id}/activities"]) {
    assert.equal(result(operation(path), { resourcePages }).kind, "pending");
  }
});

test("taxonomy restrictions preserve individual terms, site collection groups, and beta list review", () => {
  const store = "/sites/{site-id}/termStore";
  const key = "v1.0:resources/termstore-store.md";
  const resourcePages = new Map([[key, "Default language of the term store. This relationship can only be used to load a specific term set."]]);
  assert.equal(result(operation(store, "PATCH"), { resourcePages }).kind, "excluded");
  assert.equal(result(operation(store + "/sets"), { resourcePages }).kind, "excluded");
  assert.equal(result(operation(store + "/sets", "GET", "beta"), { resourcePages }).kind, "pending");
  assert.equal(result(operation(store + "/groups/{group-id}/sets"), { resourcePages }).kind, "pending");
  assert.equal(result(operation(store + "/sets/{set-id}"), { resourcePages }).kind, "pending");
  assert.equal(result(operation(store + "/sets/{set-id}/terms", "POST"), { resourcePages }).kind, "pending");
  resourcePages.set(key, "Default language of the term store.");
  assert.throws(() => result(operation(store + "/sets"), { resourcePages }), /term set/);
});

test("reciprocal navigation hints require the same leaf, parameters, body and response definitions", () => {
  const short = "/planner/tasks/{task-id}/details";
  const long = "/me/planner/tasks/{task-id}/details";
  const a = { ...operation(short), grouped: [long], parameters: ["task-id", "$select"] };
  const b = { ...operation(long), id: "v1.0:other", operationId: "other", grouped: [short],
    parameters: ["$select", "task-id"] };
  const schema = "ab".repeat(32);
  const groupSchemas = new Map([[a.id, schema], [b.id, schema]]);
  const page = "v1.0:api/plannertaskdetails-get.md";
  const input = {
    pageScopes: new Map([[page, ["Tasks.Read"]]]), groupSchemas,
    operationEvidence: new Map([[b.id, { url: "https://learn.microsoft.com/graph/api/plannertaskdetails-get?view=graph-rest-1.0" }]]),
  };
  const decisions = eligibility({ ...input, sources: [a, b] });
  assert.deepEqual(decisions.map(row => row.kind), ["pending", "pending"]);
  assert.equal(decisions[1]?.evidence, page + ", " + a.id);
  assert.equal(decisions[0]?.evidence, undefined);
  assert.deepEqual(eligibility({ ...input, sources: [b, a] }).reverse(), decisions);
  for (const change of [{ grouped: [] }, { method: "PATCH" }, { body: true }, { parameters: ["$expand"] },
    { topic: "Teams" }, { version: "beta", id: "beta:operation" }]) {
    assert.equal(eligibility({ ...input, sources: [{ ...a, ...change }, b] })[1]?.evidence, page);
  }
  const path = "/planner/tasks/{task-id}/messages";
  assert.equal(eligibility({ ...input, sources: [{ ...a, path }, { ...b, grouped: [path] }] })[1]?.evidence, page);
  groupSchemas.set(a.id, "de".repeat(32));
  assert.equal(eligibility({ ...input, sources: [a, b] })[1]?.evidence, page);
  groupSchemas.delete(a.id);
  assert.equal(eligibility({ ...input, sources: [a, b] })[1]?.evidence, page);
  assert.equal(eligibility({ ...input, sources: [b] })[0]?.evidence, page);
});

test("sponsorship and connector administration preserve user membership, content reads and label evaluation", () => {
  const resourcePages = new Map([
    ["beta:resources/user.md", "Directory objects that this user sponsors. [Attest](../api/user-attest.md)"],
    ["beta:resources/security-sensitivitylabel.md", "The admin-defined description for the label."],
    ["beta:resources/externalconnectors-externalitem.md", "An item added to a Microsoft Graph connection."],
  ]);
  const labels = "/me/security/informationProtection/sensitivityLabels";
  const item = "/external/connections/{externalConnection-id}/items/{externalItem-id}";
  assert.equal(result(operation("/me/sponsorOf", "GET", "beta"), { resourcePages }).kind, "excluded");
  assert.equal(result(operation("/me/microsoft.graph.identityGovernance.attest", "POST", "beta"), { resourcePages }).kind, "excluded");
  for (const path of [item, labels]) {
    assert.equal(result(operation(path, "PATCH", "beta"), { resourcePages }).kind, "excluded");
    assert.equal(result(operation(path, "GET", "beta"), { resourcePages }).kind, "pending");
  }
  for (const path of [labels + "/evaluateApplication", "/me/memberOf", "/search/query", "/me/approvals"]) {
    assert.equal(result(operation(path, "POST", "beta"), { resourcePages }).kind, "pending");
  }
});

test("Purview audit records require their own evidence and preserve content evaluation", () => {
  for (const version of ["v1.0", "beta"]) {
    const records = version + ":resources/contentactivity.md";
    const logs = version + ":resources/activitiescontainer.md";
    const resourcePages = new Map([
      [records, "audit data from content processing for Microsoft Purview"],
      [logs, "activity logs related to Microsoft Purview data security and governance"],
    ]);
    const path = "/users/{user-id}/dataSecurityAndGovernance/";
    const row = operation(path + "activities/contentActivities", "POST", version);
    assert.equal(result(row, { resourcePages }).evidence, records);
    assert.equal(result(operation("/me/dataSecurityAndGovernance/activities", "GET", version), { resourcePages }).evidence, logs);
    for (const other of ["processContent", "sensitivityLabels", "activities/unknown"]) {
      assert.equal(result(operation(path + other, "GET", version), { resourcePages }).kind, "pending");
    }
    resourcePages.delete(records);
    assert.throws(() => result(row, { resourcePages }), /resource evidence/);
  }
});

test("only the reviewed beta hardware key identifies the workplace sensor alias", () => {
  const path = "/workplace/sensorDevices(deviceId='{deviceId}')";
  const key = "beta:resources/workplacesensordevice.md";
  const resourcePages = new Map([[key, "hardware capable of hosting multiple sensors"]]);
  const row = operation(path, "GET", "beta");
  assert.equal(result(row, { resourcePages }).evidence, key);
  assert.equal(result(operation(path), { resourcePages }).kind, "pending");
  assert.equal(result(operation(path.replace("deviceId=", "other="), "GET", "beta"), { resourcePages }).kind, "pending");
  resourcePages.set(key, "changed");
  assert.throws(() => result(row, { resourcePages }), /resource evidence/);
});

test("open extension storage needs an exact request and a versioned open extension relationship", () => {
  const owner = "v1.0:resources/message.md";
  const target = "v1.0:resources/opentypeextension.md";
  const resourcePages = new Map([
    [owner, "|extensions|[extension](extension.md) collection|The collection of open extensions defined for the message. Nullable.|"],
    [target, "Extensions have no defined properties or structure, so you can store multiple values in a single extension."],
  ]);
  const item = "/me/mailFolders/{mailFolder-id}/childFolders/{mailFolder-id1}/messages/{message-id}";
  const path = item + "/extensions";
  const row = operation(path + "/{extension-id}", "PATCH");
  assert.equal(result(row, { resourcePages }).evidence, owner + ", " + target);
  for (const [request, method] of [[path, "GET"], [path, "POST"], [path + "/$count", "GET"],
    [path + "/{extension-id}", "GET"], [path + "/{extension-id}", "DELETE"]] as const) {
    assert.equal(result(operation(request, method), { resourcePages }).kind, "excluded");
  }
  for (const request of [item, item + "/singleValueExtendedProperties", item + "/multiValueExtendedProperties",
    "/sites/{site-id}/lists/{list-id}/items/{listItem-id}/fields", "/me/notices/{notice-id}/extensions",
    path + "/{extension-id}/content", path + "/{other-id}", path + "Backup", "/sites/{site-id}/extensions"]) {
    assert.equal(result(operation(request), { resourcePages }).kind, "pending");
  }
  assert.equal(result(operation(path, "DELETE"), { resourcePages }).kind, "pending");
  assert.equal(result({ ...row, documentation: ["unrelated"] }, { resourcePages }).kind, "pending");
  assert.equal(result(row).kind, "pending");
  resourcePages.set(owner, "|extensions|[extension](extension.md) collection|Other content.|");
  assert.throws(() => result(row, { resourcePages }), /application evidence/);
  resourcePages.delete(owner);
  assert.throws(() => result(row, { resourcePages }), /application evidence/);
});

test("nested change notification requests preserve ordinary list, drive and unrelated subscription tasks", () => {
  const owner = "beta:resources/list.md";
  const target = "beta:resources/subscription.md";
  const resourcePages = new Map([
    [owner, "| subscriptions | [subscription](subscription.md) collection | The set of subscriptions on the list. |"],
    [target, "allows a client app to receive change notifications about changes to data in Microsoft Graph."],
  ]);
  const list = "/sites/{site-id}/lists/{list-id}";
  const row = operation(list + "/subscriptions/{subscription-id}/reauthorize", "POST", "beta");
  assert.equal(result(row, { resourcePages }).evidence, owner + ", " + target);
  const socket = documentationSource("beta", "subscriptions-socketio", ["Files.Read"], {
    topic: "Files", subgroup: "drives", request: "GET /drives/{}/list/subscriptions/socketIo",
  });
  assert.equal(result(socket, { resourcePages }).kind, "excluded");
  for (const path of [list, list + "/items", list + "/subscriptions/{subscription-id}/items",
    "/me/drive/root", "/me/workflows/{workflow-id}/subscriptions", "/me/drive/root/subscriptions/socketIo"]) {
    assert.equal(result(operation(path, "GET", "beta"), { resourcePages }).kind, "pending");
  }
  assert.throws(() => result({ ...row, version: "v1.0", id: "v1.0:operation" }, { resourcePages }), /application evidence/);
  resourcePages.delete(target);
  assert.throws(() => result(row, { resourcePages }), /application evidence/);
});

test("resource-specific Teams application grants preserve membership, tabs and user permissions", () => {
  const path = "/groups/{group-id}/team";
  const resourcePages = new Map([
    ["v1.0:resources/team.md", "A collection of permissions granted to apps to access the team."],
    ["v1.0:resources/resourcespecificpermissiongrant.md", "Specifies the permission that a specific Microsoft Entra app has."],
  ]);
  const row = operation(path + "/permissionGrants");
  assert.equal(result(row, { resourcePages }).evidence, [...resourcePages.keys()].join(", "));
  for (const suffix of ["/members", "/tabs", "/permissions", "/permissionGrants/{other-id}", "/permissionGrants/{resourceSpecificPermissionGrant-id}/content"]) {
    assert.equal(result(operation(path + suffix), { resourcePages }).kind, "pending");
  }
  resourcePages.delete("v1.0:resources/team.md");
  assert.throws(() => result(row, { resourcePages }), /administration evidence/);
});

test("Teams migration needs the exact resource action, linked page and explicit denial", () => {
  const api = "v1.0:api/channel-startmigration.md";
  const target = "v1.0:resources/channel.md";
  const row = operation("/teams/{team-id}/primaryChannel/startMigration", "POST");
  const url = "https://learn.microsoft.com/graph/api/channel-startmigration?view=graph-rest-1.0";
  const input = {
    resourcePages: new Map([[target, "[Start migration](../api/channel-startmigration.md)"]]),
    pageScopes: new Map([[api, []]]), unsupported: new Set([api]), operationEvidence: new Map([[row.id, { url }]]),
  };
  assert.equal(result(row, input).evidence, target + ", " + api);
  for (const change of [{ scopes: ["ChannelMessage.Send"] }, { method: "GET" },
    { path: "/teams/{team-id}/primaryChannel/messages" }, { path: "/teams/{team-id}/primaryChannel/completeMigration" },
    { path: "/me/chats/{chat-id}/startMigration" }, { path: "/chats/{chat-id}/messages/delta()" }]) {
    assert.equal(result({ ...row, ...change }, input).kind, "pending");
  }
  assert.equal(result(row, { ...input, unsupported: new Set() }).kind, "pending");
  assert.equal(result(row, { ...input, pageScopes: new Map([[api, ["Other.Scope"]]]) }).kind, "pending");
  assert.equal(result(row, { ...input, operationEvidence: new Map() }).kind, "pending");
  input.resourcePages.set(target, "different method");
  assert.throws(() => result(row, input), /administration evidence/);
});

test("Places administration targets building definitions and geometry, leaving all check-ins and lookups", () => {
  const place = "/places/{place-id}";
  const level = place + "/graph.building/map/levels/{levelMap-id}";
  const resourcePages = new Map([
    ["beta:resources/place.md", "Represents different space types within a tenant."],
    ["beta:resources/levelmap.md", "defines the physical floor structure within a building."],
  ]);
  for (const path of [place, level]) {
    assert.equal(result(operation(path, "PATCH", "beta"), { resourcePages }).kind, "excluded");
    assert.equal(result(operation(path, "GET", "beta"), { resourcePages }).kind, "pending");
  }
  for (const path of [place + "/graph.building/checkIns", place + "/graph.room/checkIns",
    "/me/settings/workHoursAndLocations", "/me/calendar/events", level + "/unknown"]) {
    assert.equal(result(operation(path, "POST", "beta"), { resourcePages }).kind, "pending");
  }
  resourcePages.delete("beta:resources/levelmap.md");
  assert.throws(() => result(operation(level, "PATCH", "beta"), { resourcePages }), /administration evidence/);
});

test("eligibility route digests bind typed owners, methods and all members independently of input order", () => {
  const a = "beta operation POST /places";
  const b = "v1.0 operation POST /places";
  const digest = createHash("sha256").update(a + " place\n" + b + " place").digest("hex");
  const routes = new Map([[b, "place"], [a, "place"]]);
  verifyRoutes(routes, digest);
  routes.delete(b);
  assert.throws(() => verifyRoutes(routes, digest), /eligibility route/);
  routes.set(b, "roomlist");
  assert.throws(() => verifyRoutes(routes, digest), /eligibility route/);
  routes.set(b, "place");
  routes.set(a.replace("POST", "GET"), "place");
  assert.throws(() => verifyRoutes(routes, digest), /eligibility route/);
});
