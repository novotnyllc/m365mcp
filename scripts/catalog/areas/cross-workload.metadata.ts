import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { registerGovernance } from "./cross-workload.governance.ts";
import type { Source } from "../families.ts";

// These schema citations are specific to this metadata revision. Bind each operation
// (including actions and counts) to its path, verb and identifier before citing it.
const commit = "3b4f454d217534ce29fe01d4132dd17a3ce3f415";
type Fact = { line: number; model: string; reason: string };
type Entry = Fact & { version: string; path: string; method: string; operationId: string };
const reviewed = new Map<string, Entry>();
function add(version: string, fact: Fact, path: string, operations: Record<string, string>) {
  for (const [method, operationId] of Object.entries(operations)) {
    const id = version + ":" + operationId;
    assert(!reviewed.has(id));
    reviewed.set(id, { version, path, method, operationId, ...fact });
  }
}

for (const [version, line] of [["v1.0", 852473], ["beta", 1343660]] as const) {
  const registration = { line, model: "agentRegistration",
    reason: "Agent registration manages Entra agent identity, server authentication and publishing ownership." };
  add(version, registration, "/copilot/agentRegistrations", { POST: "copilot.CreateAgentRegistrations" });
  add(version, registration, "/copilot/agentRegistrations/{agentRegistration-id}", {
    GET: "copilot.GetAgentRegistrations", PATCH: "copilot.UpdateAgentRegistrations", DELETE: "copilot.DeleteAgentRegistrations",
  });
}

for (const [root, prefix] of [["/me", "me"], ["/users/{user-id}", "users"], ["/groups/{group-id}", "groups"]] as const) {
  add("v1.0", { line: 878108, model: "onPremisesSyncBehavior",
    reason: "Directory synchronization control manages whether a user or group is cloud-managed." },
  root + "/onPremisesSyncBehavior", { GET: prefix + ".GetOnPremisesSyncBehavior",
    PATCH: prefix + ".UpdateOnPremisesSyncBehavior", DELETE: prefix + ".DeleteOnPremisesSyncBehavior" });
}

const provider = "/approvalWorkflowProviders";
const providerItem = provider + "/{approvalWorkflowProvider-id}";
const configuration = { line: 1350987, model: "approvalWorkflowProvider",
  reason: "Provisioning the approval workflow provider configures the service behind business flows and governance templates." };
add("beta", configuration, provider, { POST: "approvalWorkflowProviders.approvalWorkflowProvider.CreateApprovalWorkflowProvider" });
add("beta", configuration, providerItem, {
  PATCH: "approvalWorkflowProviders.approvalWorkflowProvider.UpdateApprovalWorkflowProvider",
  DELETE: "approvalWorkflowProviders.approvalWorkflowProvider.DeleteApprovalWorkflowProvider",
});

// Only these collections have all six explicitly reviewed routes. Preserve
// workflow decisions, exact-match lookups and classification of user content.
function collection(fact: Fact, path: string, slot: string, prefix: string, name: string, count: string) {
  add("beta", fact, path, { GET: prefix + ".List" + name, POST: prefix + ".Create" + name });
  add("beta", fact, path + "/$count", { GET: count });
  add("beta", fact, path + "/{" + slot + "}", {
    GET: prefix + ".Get" + name, PATCH: prefix + ".Update" + name, DELETE: prefix + ".Delete" + name,
  });
}
collection({ line: 1382327, model: "governancePolicyTemplate",
  reason: "Workflow template administration manages governance policy and business flow settings." },
providerItem + "/policyTemplates", "governancePolicyTemplate-id", "approvalWorkflowProviders", "PolicyTemplates",
"approvalWorkflowProviders.policyTemplates.GetCount-acfa");

const store = "/dataClassification/exactMatchDataStores";
const sessions = store + "/{exactMatchDataStore-id}/sessions";
const sessionItem = sessions + "/{exactMatchSession-id}";
const ingestion = "Data classification infrastructure manages exact-match reference stores, upload agents and checksum-bound ingestion sessions.";
const session = { line: 1380088, model: "exactMatchSession", reason: ingestion };
const agent = { line: 1380186, model: "exactMatchUploadAgent", reason: ingestion };
collection({ line: 1379982, model: "exactMatchDataStore", reason: ingestion }, store, "exactMatchDataStore-id",
  "dataClassification", "ExactMatchDataStores", "dataClassification.exactMatchDataStores.GetCount-6319");
collection(agent, "/dataClassification/exactMatchUploadAgents", "exactMatchUploadAgent-id",
  "dataClassification", "ExactMatchUploadAgents", "dataClassification.exactMatchUploadAgents.GetCount-6b1e");
collection(session, sessions, "exactMatchSession-id", "dataClassification.exactMatchDataStores",
  "Sessions", "dataClassification.exactMatchDataStores.sessions.GetCount-6f25");
add("beta", agent, sessionItem + "/uploadAgent", {
  GET: "dataClassification.exactMatchDataStores.sessions.GetUploadAgent",
  PATCH: "dataClassification.exactMatchDataStores.sessions.UpdateUploadAgent",
  DELETE: "dataClassification.exactMatchDataStores.sessions.DeleteUploadAgent",
});
for (const action of ["cancel", "commit", "renew"]) {
  add("beta", session, sessionItem + "/" + action, {
    POST: "dataClassification.exactMatchDataStores.exactMatchDataStore.sessions.exactMatchSession." + action,
  });
}

// Only the records-management roots qualify. Keep label and content operations
// outside this set even when they share a security path prefix.
for (const [version, events, types] of [["v1.0", 948687, 948703], ["beta", 1551300, 1551316]] as const) {
  add(version, { line: events, model: "security.triggersRoot",
    reason: "The retention-event trigger root controls when records-management retention begins." },
  "/security/triggers", { GET: "security.GetTriggers", PATCH: "security.UpdateTriggers", DELETE: "security.DeleteTriggers" });
  add(version, { line: types, model: "security.triggerTypesRoot",
    reason: "The retention-event type root defines the categories used for records-management triggers." },
  "/security/triggerTypes", { GET: "security.GetTriggerTypes", PATCH: "security.UpdateTriggerTypes", DELETE: "security.DeleteTriggerTypes" });
}

add("beta", { line: 1421329, model: "template",
  reason: "The template root holds device templates used for device onboarding in Microsoft Entra ID." },
"/templates", { GET: "templates.template.GetTemplate", PATCH: "templates.template.UpdateTemplate" });
add("beta", { line: 1439512, model: "workplace",
  reason: "The workplace root manages tenant sensor devices, separate from user room and workspace discovery." },
"/workplace", { GET: "workplace.workplace.GetWorkplace", PATCH: "workplace.workplace.UpdateWorkplace" });

add("beta", { line: 1362465, model: "copilotSetting",
  reason: "The Copilot settings root manages the people administration policy for enhanced personalization." },
"/copilot/settings", { GET: "copilot.GetSettings", PATCH: "copilot.UpdateSettings", DELETE: "copilot.DeleteSettings" });

registerGovernance(add);

export function administration(source: Source) {
  const row = reviewed.get(source.id);
  if (!row || source.kind !== "operation" || source.topic !== "Cross-workload review" ||
      row.version !== source.version || row.path !== source.path || row.method !== source.method ||
      row.operationId !== source.operationId) return;
  return { reason: row.reason, evidence: "https://github.com/microsoftgraph/msgraph-metadata/blob/" + commit +
    "/openapi/" + row.version + "/openapi.yaml#L" + row.line };
}

export function assertAdministrativeSources(sources: readonly Source[]) {
  const entries = sources.filter(administration);
  assert.equal(new Set(entries.map(e => e.id)).size, reviewed.size, "review administrative sources");
  const fingerprint = entries.map(e => JSON.stringify([e.id, e.documentation, e.scopes])).sort();
  assert.equal(createHash("sha256").update(JSON.stringify(fingerprint)).digest("hex"),
    "0a9fb29bf8f1b04e4b893b9a039b0779cb894a032022aa7fc7fe04ebf4508903", "review administrative permissions and pages");
}

export function assertAdministrativeModels(version: string, revision: string, yaml: string,
  paths: Record<string, unknown>, schemas: Record<string, unknown>) {
  assert.equal(revision, commit, "review administrative metadata revision");
  const entries = [...reviewed.values()].filter(r => r.version === version);
  assert(entries.length);
  const evidence = new Map<string, unknown>();
  for (const { path, method, operationId, line, model } of entries) {
    const data = paths[path] as Record<string, { operationId?: string }> | undefined;
    assert.equal(data?.[method.toLowerCase()]?.operationId, operationId, "review operation " + path);
    evidence.set(path, data);
    const key = "microsoft.graph." + model;
    if (!evidence.has(key)) {
      const token = "\n    " + key + ":\n";
      const index = yaml.indexOf(token);
      assert(index >= 0 && schemas[key], "review administration model " + key);
      let actual = 2;
      for (let i = yaml.indexOf("\n"); i < index; i = yaml.indexOf("\n", i + 1)) actual++;
      assert.equal(actual, line, "review schema citation " + key);
      evidence.set(key, schemas[key]);
    }
  }
  if (version === "beta") {
    for (const name of ["exactMatchDataStoreBase", "exactMatchSessionBase", "copilotPeopleAdminSetting", "enhancedPersonalizationSetting",
      "businessFlowSettings", "governancePolicy", "accessReviewSettings"]) {
      evidence.set(name, schemas["microsoft.graph." + name]);
    }
    for (const route of ["businessFlows", "businessFlowsWithRequestsAwaitingMyDecision"]) {
      const path = providerItem + "/" + route + "/{businessFlow-id}/recordDecisions";
      evidence.set(path, paths[path]);
    }
  } else {
    for (const name of ["user", "group"]) {
      evidence.set(name, schemas["microsoft.graph." + name]);
    }
  }
  assert.equal(createHash("sha256").update(JSON.stringify([...evidence])).digest("hex"),
    version === "beta" ? "128ce27e433b6c7b0e372f7cf95b33441b12cb4634f3e0b052c419e917c4de15" :
      "e2ceb4147be24bc4ca2e825f0786d5aa9abf04c25cf0792bddf2f24a87376d5c", "review administrative routes and schemas");
}
