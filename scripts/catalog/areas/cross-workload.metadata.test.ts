import assert from "node:assert/strict";
import { test } from "node:test";
import { classify, type Source } from "../families.ts";
import { area } from "./cross-workload-review.ts";
import { administration, assertAdministrativeModels, assertAdministrativeSources } from "./cross-workload.metadata.ts";

function row(method: string, path: string, operationId: string, version = "beta"): Source {
  return { topic: area.topic, version, id: version + ":" + operationId, kind: "operation",
    method, path, operationId, documentation: [], grouped: [], scopes: [], subgroup: "fixture",
    selector: path.split("/")[1] ?? "", unusual: false, body: false, parameters: [] };
}

const agent = row("POST", "/copilot/agentRegistrations", "copilot.CreateAgentRegistrations");
const revision = "3b4f454d217534ce29fe01d4132dd17a3ce3f415";

test("registration, directory sync, workflow policy and reference ingestion require exact administrative targets", () => {
  const store = "/dataClassification/exactMatchDataStores/{exactMatchDataStore-id}";
  const providers = "/approvalWorkflowProviders/{approvalWorkflowProvider-id}";
  for (const source of [agent, row("PATCH", "/me/onPremisesSyncBehavior", "me.UpdateOnPremisesSyncBehavior", "v1.0"),
    row("GET", providers + "/policyTemplates", "approvalWorkflowProviders.ListPolicyTemplates"),
    row("DELETE", store, "dataClassification.DeleteExactMatchDataStores"),
    row("POST", store + "/sessions/{exactMatchSession-id}/commit",
      "dataClassification.exactMatchDataStores.exactMatchDataStore.sessions.exactMatchSession.commit")]) {
    assert.equal(classify(area, source)?.status, "excluded");
    assert.equal(administration({ ...source, method: "PUT" }), undefined);
    assert.equal(administration({ ...source, path: source.path + "/other" }), undefined);
    assert.equal(administration({ ...source, version: "preview" }), undefined);
    assert.equal(administration({ ...source, topic: "Mail" }), undefined);
    assert.equal(administration({ ...source, id: "beta:other" }), undefined);
  }
  for (const source of [row("GET", providers + "/businessFlowsWithRequestsAwaitingMyDecision", "requests"),
    row("POST", store + "/lookup", "dataClassification.exactMatchDataStores.exactMatchDataStore.lookup"),
    row("GET", "/copilot/agentRegistrations", "copilot.ListAgentRegistrations"),
    row("GET", "/me/onPremisesSyncBehavior", "me.GetOnPremisesSyncBehavior")]) {
    assert.equal(administration(source), undefined);
  }
});

test("a GitHub citation binds only its exact repository, revision, file, schema line and source", () => {
  const evidence = "https://github.com/microsoftgraph/msgraph-metadata/blob/" + revision + "/openapi/beta/openapi.yaml#L1343660";
  assert.equal(administration(agent)?.evidence, evidence);
  for (const invalid of [evidence.replace(revision, "main"), evidence.replace("beta", "v1.0"),
    evidence.replace("microsoftgraph", "other"), evidence + "1", evidence.replace("openapi.yaml", "other.yaml")]) {
    const classifyFake = () => ({ task: "test", effect: "test", target: "test", status: "excluded" as const,
      reason: "bad pin", evidence: invalid });
    assert.throws(() => classify({ topic: area.topic, rules: [{ id: "test", classify: classifyFake }] }, agent), /source evidence/);
    if (agent.kind === "operation") {
      assert.throws(() => classify({ topic: area.topic, rules: [{ id: "test", classify: classifyFake }] },
        { ...agent, documentation: [invalid] }), /source evidence/);
    }
  }
  assert.throws(() => assertAdministrativeModels("beta", "main", "", {}, {}), /revision/);
  assert.throws(() => assertAdministrativeModels("beta", revision, "", {}, {}), /review operation/);
  assert.throws(() => assertAdministrativeSources([agent]), /review administrative sources/);
});

test("retention controls, device provisioning and organization settings do not cover user operations", () => {
  for (const version of ["v1.0", "beta"]) {
    for (const [path, name] of [["/security/triggers", "Triggers"], ["/security/triggerTypes", "TriggerTypes"]] as const) {
      for (const [method, verb] of [["GET", "Get"], ["PATCH", "Update"], ["DELETE", "Delete"]] as const) {
        const control = row(method, path, "security." + verb + name, version);
        assert.equal(classify(area, control)?.status, "excluded");
        assert.equal(administration({ ...control, path: "/security/informationProtection" }), undefined);
      }
    }
    for (const [path, name] of [["/templates", "templates.template.GetTemplate"],
      ["/workplace", "workplace.workplace.GetWorkplace"], ["/copilot/settings", "copilot.GetSettings"]] as const) {
      assert.equal(classify(area, row("GET", path, name, version))?.status === "excluded", version === "beta");
    }
    assert.equal(administration(row("GET", "/me/settings", "me.GetSettings", version)), undefined);
    assert.equal(administration(row("POST", "/copilot/retrieval", "copilot.retrieval", version)), undefined);
  }
});
