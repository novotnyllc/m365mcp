import assert from "node:assert/strict";
import { test } from "node:test";
import { classify, type Source } from "../families.ts";
import { area } from "./cross-workload-review.ts";
import { administration } from "./cross-workload.metadata.ts";
import { assertGovernanceReferences, assertGovernanceTasks, registerGovernance } from "./cross-workload.governance.ts";

function row(method: string, path: string, operationId: string, version = "beta"): Source {
  return { topic: area.topic, version, id: version + ":" + operationId, kind: "operation",
    method, path, operationId, documentation: [], grouped: [], scopes: [], subgroup: "fixture",
    selector: path.split("/")[1] ?? "", unusual: false, body: false, parameters: [] };
}

test("governance actions require the exact operation, verb, version, path, type and topic", () => {
  const ids = new Set<string>();
  registerGovernance((version, fact, path, operations) => {
    for (const [method, operationId] of Object.entries(operations)) {
      const source = row(method, path, operationId, version);
      ids.add(source.id);
      assert.equal(classify(area, source)?.status, "excluded", source.id);
      assert(administration(source)?.evidence.endsWith("/" + version + "/openapi.yaml#L" + fact.line));
      assert.equal(administration({ ...source, method: "GET" }), undefined);
      assert.equal(administration({ ...source, version: "preview" }), undefined);
      assert.equal(administration({ ...source, topic: "SharePoint" }), undefined);
      assert.equal(administration({ ...source, path: path + "/evaluate" }), undefined);
      assert.equal(administration({ ...source, id: source.id + ".new" }), undefined);
      if (source.kind === "operation") assert.equal(administration({ ...source, operationId: operationId + ".new" }), undefined);
    }
  });
  assert.equal(ids.size, 114);
});

test("policy consumers, profile changes, service discovery and membership checks remain independent", () => {
  for (const source of [
    row("GET", "/me/dataSecurityAndGovernance/sensitivityLabels", "me.dataSecurityAndGovernance.ListSensitivityLabels", "v1.0"),
    row("GET", "/me/security/informationProtection/labelPolicySettings", "me.security.informationProtection.GetLabelPolicySettings"),
    row("GET", "/solutions/businessScenarios/{businessScenario-id}", "solutions.GetBusinessScenarios"),
    row("GET", "/agents/discoverCopilotTools()", "agents.discoverCopilotTools"),
    row("PATCH", "/me", "me.UpdateUser"),
    row("POST", "/groups/{group-id}/evaluateDynamicMembership", "groups.group.evaluateDynamicMembership"),
    row("POST", "/me/dataSecurityAndGovernance/processContent", "me.dataSecurityAndGovernance.processContent"),
    row("POST", "/me/informationProtection/dataLossPreventionPolicies/evaluate", "me.informationProtection.dataLossPreventionPolicies.evaluate"),
  ]) {
    assert.equal(administration(source), undefined);
    assert.notEqual(classify(area, source)?.status, "excluded", source.id);
  }
});

test("the tenant label reference requires a versioned named model, page, request and exact permission evidence", () => {
  const source = row("GET", "/security/dataSecurityAndGovernance/sensitivityLabels/{sensitivityLabel-id}",
    "security.dataSecurityAndGovernance.GetSensitivityLabels", "v1.0");
  const input = { sources: [source], pageScopes: new Map<string, string[]>(), resourcePages: new Map<string, string>(),
    models: new Map([[source.id, { response: "microsoft.graph.security.sensitivityLabel" }]]),
    apiRequests: new Map<string, Set<string>>() };
  assert.throws(() => assertGovernanceReferences(input), /tenant label definition/);
  input.models.set(source.id, { response: "microsoft.graph.sensitivityLabel" });
  assert.throws(() => assertGovernanceReferences(input), /tenantdatasecurityandgovernance/);
  input.resourcePages.set("v1.0:resources/tenantdatasecurityandgovernance.md", "applicable across the entire tenant");
  assert.throws(() => assertGovernanceReferences(input), /reference request/);
  input.apiRequests.set("v1.0:api/sensitivitylabel-get.md", new Set(["GET /security/dataSecurityAndGovernance/sensitivityLabels/{}"]));
  assert.throws(() => assertGovernanceReferences(input), /permission evidence/);
});

test("workflow decisions, policy evaluation and user scope computation must survive definition exclusions", () => {
  for (const [mutation, action] of [
    ["beta:approvalWorkflowProviders.UpdateBusinessFlowsWithRequestsAwaitingMyDecision",
      "beta:approvalWorkflowProviders.approvalWorkflowProvider.businessFlowsWithRequestsAwaitingMyDecision.businessFlow.recordDecisions"],
    ["beta:informationProtection.CreateDataLossPreventionPolicies", "beta:informationProtection.dataLossPreventionPolicies.evaluate"],
    ["v1.0:users.dataSecurityAndGovernance.DeleteProtectionScopes", "v1.0:users.user.dataSecurityAndGovernance.protectionScopes.compute"],
  ] as const) {
    const change = { sourceId: mutation, kind: "excluded" };
    assertGovernanceTasks([change, { sourceId: action, kind: "pending" }]);
    assertGovernanceTasks([change, { sourceId: action, kind: "selected", transportId: "test" }]);
    assert.throws(() => assertGovernanceTasks([change]), /missing user governance action/);
    for (const kind of ["excluded", "selected"]) {
      assert.throws(() => assertGovernanceTasks([change, { sourceId: action, kind }]), /missing user governance action/);
    }
  }
});
