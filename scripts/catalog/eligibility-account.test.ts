import assert from "node:assert/strict";
import test from "node:test";
import { assertEligibleCounterparts, eligibility } from "./eligibility.ts";
import { assertManagementPages } from "./eligibility-management.ts";
import type { Source } from "./families.ts";

function source(method: string, path: string, operationId: string, version = "v1.0"): Extract<Source, { kind: "operation" }> {
  return { kind: "operation", topic: "Cross-workload review", method, path, operationId, version,
    id: version + ":" + operationId, subgroup: "fixture", grouped: [], documentation: [], scopes: [],
    selector: path.split("/")[1] ?? "", body: method === "PATCH" || method === "POST", unusual: false, parameters: [] };
}
const notice = {
  retirement: "2026-01/Removal", removalDate: "2028-01-01",
  description: "This API is deprecated and will stop returning data after January, 2028.",
};
const cutoff = "This API is deprecated and will stop returning data after November 2026.";
const relationship = "calculated using advanced analytics and machine learning techniques.\n" +
  "| used | [usedInsight](insights-used.md) collection | Calculated relationship that identifies the latest documents viewed and modified by a user";
const methods = (...pages: string[]) => "## Methods\n|Method|Return type|\n" +
  pages.map(name => "|[Method](../api/" + name + ".md)|result|").join("\n") + "\n";
const used = "v1.0:resources/insights-used.md";
const reference = "v1.0:api/insights-list-used.md";
const projection = "microsoft.graph.usedInsight";
const insights = {
  resourcePages: new Map([["v1.0:resources/user.md", "|insights|[itemInsights](iteminsights.md) | Read-only. Nullable.|"],
    ["v1.0:resources/iteminsights.md", relationship], [used, methods("insights-list-used") + cutoff]]),
  pageScopes: new Map([[reference, ["Sites.Read.All", "Sites.ReadWrite.All"]]]),
  apiRequests: new Map([[reference, new Set(["GET /me/insights/used"])]]),
};

test("both conflicting withdrawal notices survive count review and block final selection", () => {
  const row = source("GET", "/me/insights/used/$count", "me.insights.used.GetCount-c703");
  const input = { ...insights, sources: [row], operationEvidence: new Map([[row.id, notice]]),
    models: new Map([[row.id, { parent: projection + "CollectionResponse" }]]) };
  const result = eligibility(input)[0];
  assert.equal(result?.kind, "pending");
  assert.match(result.reason, /November 2026.*2028-01-01.*January 2028/);
  assert.equal(result.evidence, [used, reference, row.id + "#x-ms-deprecation/2026-01/Removal"].join(", "));
  for (const change of [{ retirement: "deprecated" }, { removalDate: "2027-01-01" }, { description: "" }]) {
    assert.throws(() => eligibility({ ...input, operationEvidence: new Map([[row.id, { ...notice, ...change }]]) }), /retirement/);
  }
  const resourcePages = new Map(insights.resourcePages).set(used, methods("insights-list-used"));
  assert.throws(() => eligibility({ ...input, resourcePages }), /resource evidence/);
  for (const kind of ["selected", "excluded"]) {
    assert.throws(() => assertEligibleCounterparts([{ sourceId: row.id, kind }]), /reconcile insight cutoff/);
  }
});

test("an updated list-page notice requires explicit reconciliation even if metadata is unchanged", () => {
  const pages = new Map([
    ["contenttype-publish", "present in the content type hub site."],
    ["contenttype-unpublish", "Unpublish a [contentType][] from a content type hub site."],
    ["contenttype-associatewithhubsites", "enforced on existing lists in the hub sites"],
    ["chat-delete", "this operation only works for tenant admins and Teams service admins."],
  ]);
  pages.set("deletedchat-undodelete", "This operation is not supported for non-admin users.");
  for (const slug of ["chats-getallmessages", "chat-getallretainedmessages", "channel-getallmessages", "channel-getallretainedmessages"]) {
    pages.set(slug, "[Export content with the Microsoft Teams export APIs]");
  }
  for (const feed of ["used", "shared"]) {
    pages.set("insights-list-" + feed, "The `/insights/" + feed + "` API is deprecated and will stop returning data after November 2026.");
  }
  assertManagementPages("v1.0", pages);
  for (const feed of ["used", "shared"]) {
    assert.throws(() => assertManagementPages("v1.0", new Map(pages).set("insights-list-" + feed, "changed")), /insights-list-/);
  }
});

test("calculated insights require exact resource, method, model and no conflicting mutation contract", () => {
  const row = source("POST", "/me/insights/used", "me.insights.CreateUsed");
  const input = { ...insights, sources: [row], models: new Map([[row.id, {
    parent: "microsoft.graph.itemInsights", target: projection + "CollectionResponse", request: projection, response: projection,
  }]]) };
  const result = eligibility(input)[0];
  assert.equal(result?.kind, "excluded");
  assert.match(result.reason, /calculates/);
  assert.throws(() => assertEligibleCounterparts([result]), /missing user task/);
  assert.throws(() => eligibility({ ...input, sources: [{ ...row, path: "/me/settings/itemInsights" }] }), /insight route/);
  assert.throws(() => eligibility({ ...input, models: new Map() }), /insight model/);
  const writable = new Map(input.resourcePages).set("v1.0:resources/user.md", "|insights|[itemInsights](iteminsights.md) | Writable.|");
  assert.throws(() => eligibility({ ...input, resourcePages: writable }), /user relationship/);
  const changed = new Map(input.resourcePages).set(used, methods("insights-list-used", "insights-create-used"));
  assert.throws(() => eligibility({ ...input, resourcePages: changed }), /documented methods/);
  const apiRequests = new Map(input.apiRequests).set("v1.0:api/other.md", new Set(["POST /me/insights/used"]));
  assert.throws(() => eligibility({ ...input, apiRequests }), /write reference/);
});

test("owner restrictions do not extend to membership or to the actual owners list", () => {
  const row = source("GET", "/groups/{group-id}/owners/graph.group/$count", "groups.Owners.GetCount.AsGroup-a694");
  const page = "v1.0:api/group-list-owners.md";
  const input = { sources: [row], models: new Map([[row.id, { parent: "microsoft.graph.groupCollectionResponse" }]]),
    resourcePages: new Map([["v1.0:resources/group.md", "The owners of the group who can be users or service principals."]]),
    apiRequests: new Map([[page, new Set(["GET /groups/{}/owners"])]]),
    pageScopes: new Map([[page, ["Directory.Read.All", "Group.Read.All", "Group.ReadWrite.All", "GroupMember.Read.All", "GroupMember.ReadWrite.All"]]]),
  };
  const result = eligibility(input)[0];
  assert.equal(result?.kind, "excluded");
  assert.throws(() => assertEligibleCounterparts([result]), /missing user task/);
  assertEligibleCounterparts([result, { sourceId: "v1.0:groups.ListOwners", kind: "selected", transportId: "mail.groups.owners" }]);
  assert.throws(() => eligibility({ ...input, resourcePages: new Map() }), /resource evidence/);
  assert.throws(() => eligibility({ ...input, sources: [{ ...row, path: row.path.replace("owners", "members") }] }), /account route/);
  const member = source("GET", row.path.replace("owners", "members"), "groups.Members.GetCount.AsGroup-other");
  assert.equal(eligibility({ ...input, sources: [member] })[0]?.kind, "pending");
});

test("the policy trigger needs the precise operation link and explicit work-account denials", () => {
  const row = source("POST", "/me/solutions/workingTimeSchedule/startWorkingTime", "me.solutions.workingTimeSchedule.startWorkingTime");
  const start = "v1.0:api/workingtimeschedule-startworkingtime.md";
  const end = "v1.0:api/workingtimeschedule-endworkingtime.md";
  const field = "## Properties\n|id|String|Read-only.|\n";
  const input = {
    sources: [row], models: new Map([[row.id, { parent: "microsoft.graph.workingTimeSchedule" }]]),
    operationEvidence: new Map([[row.id, { url: "https://learn.microsoft.com/graph/api/workingtimeschedule-startworkingtime?view=graph-rest-1.0" }]]),
    resourcePages: new Map([
      ["v1.0:resources/user.md", "|solutions|[userSolutionRoot](../resources/usersolutionroot.md)| Read-Only. Nullable|"],
      ["v1.0:resources/usersolutionroot.md", "The working time schedule entity associated with the solution.\n" + field],
      ["v1.0:resources/workingtimeschedule.md", methods("workingtimeschedule-get", "workingtimeschedule-startworkingtime",
        "workingtimeschedule-endworkingtime") + field + "Trigger the policies associated with the start of working hours for a specific user.\n" +
        "Trigger the policies associated with the end of working hours for a specific user."],
    ]),
    pageScopes: new Map([[start, []], [end, []]]), unsupported: new Set([start, end]),
    apiRequests: new Map([[start, new Set(["POST /users/{}/solutions/workingTimeSchedule/startWorkingTime"])],
      [end, new Set(["POST /users/{}/solutions/workingTimeSchedule/endWorkingTime"])]]),
  };
  assert.equal(eligibility(input)[0]?.kind, "excluded");
  assert.throws(() => eligibility({ ...input, unsupported: new Set([end]) }), /denial/);
  assert.throws(() => eligibility({ ...input, operationEvidence: new Map() }), /policy action link/);
  const resourcePages = new Map(input.resourcePages).set("v1.0:resources/usersolutionroot.md",
    "The working time schedule entity associated with the solution.\n" + field + "|name|String|Editable|");
  assert.throws(() => eligibility({ ...input, resourcePages }), /account fields/);
});

test("usage report mutations depend on every field being read-only in this version", () => {
  const row = source("PATCH", "/storage/settings/quota/services/{serviceStorageQuotaBreakdown-id}",
    "storage.settings.quota.UpdateServices", "beta");
  const type = "microsoft.graph.serviceStorageQuotaBreakdown";
  const list = "beta:api/unifiedstoragequota-list-services.md";
  const detail = "beta:api/servicestoragequotabreakdown-get.md";
  const key = "beta:resources/servicestoragequotabreakdown.md";
  const breakdown = methods("unifiedstoragequota-list-services", "servicestoragequotabreakdown-get") +
    "## Properties\n|displayName|String|Read-only.|\n|id|String|Read-only.|\n|manageWebUrl|String|Read-only.|\n" +
    "|used|Int64|The number of bytes this service breakdown is consuming. Read-only.|";
  const input = {
    sources: [row], models: new Map([[row.id, { parent: "microsoft.graph.unifiedStorageQuota", request: type, target: type, response: type }]]),
    resourcePages: new Map([[key, breakdown],
      ["beta:resources/unifiedstoragequota.md", "The breakdown of services contributing to the user's quota usage."]]),
    pageScopes: new Map([[list, []], [detail, []]]), unsupported: new Set([list, detail]),
    apiRequests: new Map([[list, new Set(["GET /me/settings/storage/quota/services"])],
      [detail, new Set(["GET /me/settings/storage/quota/services/{}"])]]),
  };
  assert.equal(eligibility(input)[0]?.kind, "excluded");
  const resourcePages = new Map(input.resourcePages).set(key, breakdown.replace("Read-only.", "Writable."));
  assert.throws(() => eligibility({ ...input, resourcePages }), /account mutability/);
  const stable = source(row.method, row.path, row.operationId);
  assert.equal(eligibility({ ...input, sources: [stable] })[0]?.kind, "pending");
});

test("the Purview container cannot replace either delegated action", () => {
  const row = source("DELETE", "/me/dataSecurityAndGovernance", "me.DeleteDataSecurityAndGovernance");
  const process = "v1.0:api/userdatasecurityandgovernance-processcontent.md";
  const compute = "v1.0:api/userprotectionscopecontainer-compute.md";
  const resources = new Map([
    ["v1.0:resources/user.md", "|dataSecurityAndGovernance|[userDataSecurityAndGovernance](resource.md)| Read-only. Nullable.|"],
    ["v1.0:resources/entity.md", "The unique identifier for an entity. Read-only."],
    ["v1.0:resources/datasecurityandgovernance.md", "entry point for Microsoft Purview data security and governance features."],
    ["v1.0:resources/userprotectionscopecontainer.md", methods("userprotectionscopecontainer-compute")],
    ["v1.0:resources/userdatasecurityandgovernance.md", methods("userdatasecurityandgovernance-processcontent") +
      "## Properties\n|id|String|The unique ID of the data security and governance stream.|\n" +
      "## Relationships\n| [Compute](../api/userprotectionscopecontainer-compute.md) |"],
  ]);
  const input = {
    sources: [row], resourcePages: resources,
    models: new Map([[row.id, { parent: "microsoft.graph.user", target: "microsoft.graph.userDataSecurityAndGovernance" }]]),
    pageScopes: new Map([[process, ["Content.Process.All", "Content.Process.User"]],
      [compute, ["ProtectionScopes.Compute.All", "ProtectionScopes.Compute.User"]]]),
    apiRequests: new Map([[process, new Set(["POST /me/dataSecurityAndGovernance/processContent"])],
      [compute, new Set(["POST /me/dataSecurityAndGovernance/protectionScopes/compute"])]]),
  };
  const result = eligibility(input)[0];
  assert.equal(result?.kind, "excluded");
  const actions = ["processContent", "protectionScopes.compute"].map(operation =>
    ({ sourceId: "v1.0:me.dataSecurityAndGovernance." + operation, kind: "pending" }));
  assertEligibleCounterparts([result, ...actions]);
  for (const action of actions) assert.throws(() => assertEligibleCounterparts([result, action]), /missing user task/);
  assert.throws(() => eligibility({ ...input, pageScopes: new Map() }), /permission evidence/);
});
