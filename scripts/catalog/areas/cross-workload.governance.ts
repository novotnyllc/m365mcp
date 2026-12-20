import assert from "node:assert/strict";
import type { Evidence } from "../families.ts";
import { platformEvidence } from "../eligibility-platform.ts";

type Fact = { line: number; model: string; reason: string };
type Register = (version: string, fact: Fact, path: string, operations: Record<string, string>) => void;

// These are definitions, service controls and configuration containers. The
// user selector describes whose policy applies. It does not turn a definition
// into an assignment to an item. Leave reads and all content actions intact.
export function registerGovernance(add: Register) {
  function mutate(version: string, fact: Fact, path: string, prefix: string, name: string, slot?: string) {
    if (slot) add(version, fact, path, { POST: prefix + ".Create" + name });
    add(version, fact, path + (slot ? "/{" + slot + "}" : ""), {
      PATCH: prefix + ".Update" + name, DELETE: prefix + ".Delete" + name,
    });
  }

  const users = [["/me", "me"], ["/users/{user-id}", "users"]] as const;
  for (const [version, line, container, directory] of [
    ["beta", 1414496, 1428841, 1382914], ["v1.0", 884532, 893066, 870307],
  ] as const) {
    const definition = { line, model: "sensitivityLabel",
      reason: "Changing a sensitivity label or sublabel definition manages protection, priority and policy applicability." };
    function labels(path: string, prefix: string) {
      mutate(version, definition, path + "/sensitivityLabels", prefix, "SensitivityLabels", "sensitivityLabel-id");
      mutate(version, definition, path + "/sensitivityLabels/{sensitivityLabel-id}/sublabels",
        prefix + ".sensitivityLabels", "Sublabels", "sensitivityLabel-id1");
    }
    for (const [path, prefix] of users) {
      labels(path + "/dataSecurityAndGovernance", prefix + ".dataSecurityAndGovernance");
      mutate(version, { line: container, model: "userProtectionScopeContainer",
        reason: "The Purview protection-scope container has no settings to edit. Its compute action evaluates user protection scopes." },
      path + "/dataSecurityAndGovernance/protectionScopes", prefix + ".dataSecurityAndGovernance", "ProtectionScopes");
    }
    if (version === "beta") {
      labels("/dataClassification", "dataClassification");
      labels("/informationProtection", "informationProtection");
      for (const [path, prefix] of users) labels(path + "/informationProtection", prefix + ".informationProtection");
    }
    add(version, { line: directory, model: "group",
      reason: "Retrying federated service provisioning repairs directory group infrastructure." },
    "/groups/{group-id}/retryServiceProvisioning", { POST: "groups.group.retryServiceProvisioning" });
  }

  for (const [path, prefix] of [...users, ["", ""]] as const) {
    const root = prefix && prefix + ".";
    mutate("beta", { line: 1364581, model: "dataLossPreventionPolicy",
      reason: "Managing the named data loss prevention policy itself is policy administration. Evaluating content remains separate." },
    path + "/informationProtection/dataLossPreventionPolicies", root + "informationProtection",
    "DataLossPreventionPolicies", "dataLossPreventionPolicy-id");
    mutate("beta", { line: 1414575, model: "sensitivityPolicySettings",
      reason: "Mandatory labeling and downgrade justification are information protection policy controls." },
    path + "/informationProtection/sensitivityPolicySettings", root + "informationProtection", "SensitivityPolicySettings");

    const security = path + "/security/informationProtection";
    const service = root + "security.informationProtection";
    mutate("beta", { line: 1550115, model: "security.informationProtection",
      reason: "The Purview policy service root exposes label definitions and policy settings. Changing that root is service configuration." },
    security, root + "security", "InformationProtection");
    mutate("beta", { line: 1550139, model: "security.informationProtectionPolicySetting",
      reason: "Changing the Purview label policy controls mandatory labeling and the organizational default." },
    security + "/labelPolicySettings", service, "LabelPolicySettings");
    mutate("beta", { line: 1550748, model: "security.sensitivityLabel",
      reason: "Changing the parent label manages the Purview policy hierarchy. A parent with child labels cannot be applied to content." },
    security + "/sensitivityLabels/{sensitivityLabel-id}/parent", service + ".sensitivityLabels", "Parent");
  }
  mutate("beta", { line: 1414437, model: "sensitiveType",
    reason: "Managing the classification type definition controls sensitive information detection." },
  "/dataClassification/sensitiveTypes", "dataClassification", "SensitiveTypes", "sensitiveType-id");

  // Collection actions supply a proposed membership rule and member. The
  // separate group-ID action can check an existing membership and stays open.
  const membership = { line: 1382914, model: "group",
    reason: "Testing a proposed Entra dynamic membership rule is directory policy design." };
  add("beta", membership, "/groups/evaluateDynamicMembership", { POST: "groups.evaluateDynamicMembership" });
  add("beta", membership, "/me/joinedGroups/evaluateDynamicMembership", { POST: "me.joinedGroups.evaluateDynamicMembership" });
  add("beta", membership, "/users/{user-id}/joinedGroups/evaluateDynamicMembership",
    { POST: "users.user.joinedGroups.evaluateDynamicMembership" });

  // A businessFlow carries governancePolicy and access-review settings, even
  // under the "awaiting my decision" selector. recordDecisions takes the
  // user's reviewResult and justification on a separate action.
  for (const route of ["businessFlows", "businessFlowsWithRequestsAwaitingMyDecision"]) {
    mutate("beta", { line: 1355258, model: "businessFlow",
      reason: "The workflow definition manages governance policy, decision-maker criteria and access review settings." },
    "/approvalWorkflowProviders/{approvalWorkflowProvider-id}/" + route, "approvalWorkflowProviders",
    route === "businessFlows" ? "BusinessFlows" : "BusinessFlowsWithRequestsAwaitingMyDecision", "businessFlow-id");
  }

  const scenario = { line: 1355315, model: "businessScenario",
    reason: "Business scenario definitions configure an app developer's Planner integration. The plans and tasks retain their own review." };
  mutate("beta", scenario, "/solutions/businessScenarios", "solutions", "BusinessScenarios", "businessScenario-id");
  mutate("beta", scenario, "/solutions/businessScenarios(uniqueName='{uniqueName}')", "solutions.businessScenarios", "ByUniqueName");

  const tools = "Provisioning agent definitions and configuring named Copilot tool URLs are application integration management.";
  mutate("beta", { line: 1343189, model: "agent", reason: tools }, "/agents", "agents.agent", "Agent", "agent-id");
  mutate("beta", { line: 1362482, model: "copilotTool", reason: tools },
    "/agents/{agent-id}/copilotTools", "agents", "CopilotTools", "copilotTool-copilotToolName");
}

// Verify the reference operations against the same pin as the route and
// schema fingerprints. No scope flows from a reference to a generated write.
export function assertGovernanceReferences(input: Evidence) {
  for (const version of ["v1.0", "beta"]) {
    const id = version + ":security.dataSecurityAndGovernance.GetSensitivityLabels";
    const source = input.sources.find(s => s.id === id);
    assert(source?.method === "GET" && source.path === "/security/dataSecurityAndGovernance/sensitivityLabels/{sensitivityLabel-id}" &&
      input.models?.get(id)?.response === "microsoft.graph.sensitivityLabel", "review tenant label definition " + id);
    const { api, resource } = platformEvidence(input, source);
    resource("tenantdatasecurityandgovernance", "applicable across the entire tenant");
    api("sensitivitylabel-get", "GET /security/dataSecurityAndGovernance/sensitivityLabels/{}",
      ["SensitivityLabel.Read", "SensitivityLabels.Read.All"]);
    resource("userprotectionscopecontainer", "None. This type primarily serves as a container for actions.");
    for (const root of ["/me", "/users/{}"]) {
      api("userprotectionscopecontainer-compute", "POST " + root + "/dataSecurityAndGovernance/protectionScopes/compute",
        ["ProtectionScopes.Compute.All", "ProtectionScopes.Compute.User"]);
    }
    resource("group", "serviceProvisioningErrors", "Errors published by a federated service");
    api("group-retryserviceprovisioning", "POST /groups/{}/retryServiceProvisioning", ["Directory.ReadWrite.All", "Group.ReadWrite.All"]);
    if (version !== "beta") continue;
    resource("group", "The rule that determines members for this group if the group is a dynamic group");
    assert(input.apiRequests?.get("beta:api/group-evaluatedynamicmembership.md")?.has("POST /groups/evaluateDynamicMembership"),
      "review dynamic membership rule request");
    resource("accessreviewsettings", "Provides more settings when creating an access review");
    resource("sensitivetype", "sensitive information type (SIT) used to classify content");
    resource("security-informationprotection", "get Microsoft Purview Information Protection labels and label policies");
    resource("security-informationprotectionpolicysetting", "whether mandatory labeling is enabled", "default label for an organization");
    resource("security-sensitivitylabel", "The admin-defined description for the label", "`False` if the label is a parent with child labels");
    for (const root of ["/me", "/users/{}", ""]) {
      const request = "GET " + root + "/security/informationProtection/";
      api("security-informationprotectionpolicysetting-get", request + "labelPolicySettings", ["InformationProtectionPolicy.Read"]);
      api("security-sensitivitylabel-get", request + "sensitivityLabels/{}", ["InformationProtectionPolicy.Read"]);
    }
    resource("businessscenario", "The API allows app developers to define a [configuration for a Planner plan]");
    const admin = ["BusinessScenarioConfig.ReadWrite.All", "BusinessScenarioConfig.ReadWrite.OwnedBy"];
    api("solutionsroot-post-businessscenarios", "POST /solutions/businessScenarios", admin);
    api("businessscenario-update", "PATCH /solutions/businessScenarios/{}", admin);
    api("businessscenario-update", "PATCH /solutions/businessScenarios(uniqueName='{}')", admin);
    api("businessscenario-delete", "DELETE /solutions/businessScenarios/{}", admin);
  }
}


// Guard the distinct user actions explicitly referenced by these dispositions.
type Decision = { sourceId: string; kind: string; transportId?: string };
export function assertGovernanceTasks(decisions: readonly Decision[]) {
  const byId = new Map(decisions.map(d => [d.sourceId, d]));
  function preserve(mutation: string, task: string) {
    if (byId.get(mutation)?.kind !== "excluded") return;
    const entry = byId.get(task);
    assert(entry && (entry.kind === "pending" || (entry.kind !== "excluded" && entry.transportId)),
      "missing user governance action " + task);
  }
  for (const verb of ["Update", "Delete"]) {
    for (const version of ["v1.0:", "beta:"]) {
      for (const [user, action] of [["me", "me"], ["users", "users.user"]] as const) {
        preserve(version + user + ".dataSecurityAndGovernance." + verb + "ProtectionScopes",
          version + action + ".dataSecurityAndGovernance.protectionScopes.compute");
      }
    }
  }
  for (const verb of ["Create", "Update", "Delete"]) {
    for (const route of ["businessFlows", "businessFlowsWithRequestsAwaitingMyDecision"]) {
      const name = route === "businessFlows" ? "BusinessFlows" : "BusinessFlowsWithRequestsAwaitingMyDecision";
      preserve("beta:approvalWorkflowProviders." + verb + name,
        "beta:approvalWorkflowProviders.approvalWorkflowProvider." + route + ".businessFlow.recordDecisions");
    }
    for (const [owner, action] of [["me.", "me."], ["users.", "users.user."], ["", ""]] as const) {
      preserve("beta:" + owner + "informationProtection." + verb + "DataLossPreventionPolicies",
        "beta:" + action + "informationProtection.dataLossPreventionPolicies.evaluate");
    }
  }
}
