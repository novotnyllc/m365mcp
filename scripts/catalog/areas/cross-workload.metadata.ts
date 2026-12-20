import assert from "node:assert/strict";
import { createHash } from "node:crypto";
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
    "095423991dbd02e24ad9e9e241374085277bcafe6127bfc1f576a3c3494a51c9", "review administrative permissions and pages");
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
    for (const name of ["exactMatchDataStoreBase", "exactMatchSessionBase"]) {
      evidence.set(name, schemas["microsoft.graph." + name]);
    }
  } else {
    for (const name of ["user", "group"]) {
      evidence.set(name, schemas["microsoft.graph." + name]);
    }
  }
  assert.equal(createHash("sha256").update(JSON.stringify([...evidence])).digest("hex"),
    version === "beta" ? "bf09ba15f684ea62b836fd890adb1f8c37ab8e15e31145384898113079677d1e" :
      "37891f79e6b8ac359d30ae042cbbe5715d6a6331b01521e2bdc9dcea67a41ff0", "review administrative routes and schemas");
}
