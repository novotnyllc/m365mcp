import assert from "node:assert/strict";
import test from "node:test";
import { eligibility } from "./eligibility.ts";
import type { Evidence, Source } from "./families.ts";

function operation(topic: string, operationId: string, path: string, method = "GET"): Extract<Source, {kind: "operation"}> {
  return { id: "beta:" + operationId, operationId, version: "beta", topic, subgroup: "examples", kind: "operation",
    method, path, selector: "example", unusual: false, body: false, grouped: [], documentation: [], scopes: [], parameters: [] };
}

const templateRoot = "/teamwork/teamTemplates/{teamTemplate-id}/definitions/{teamTemplateDefinition-id}/teamDefinition";
const planPath = templateRoot + "/channels/{channel-id}/planner/plans";
const plan = operation("Tasks", "teamwork.teamTemplates.definitions.teamDefinition.channels.planner.ListPlans", planPath);
const templatePage = "beta:api/teamtemplatedefinition-get-teamdefinition.md";
const livePage = "beta:api/teamschannelplanner-list-plans.md";

function templateEvidence() {
  return {
    pageScopes: new Map([[templatePage, ["TeamTemplates.Read"]], [livePage, ["Tasks.Read", "Tasks.ReadWrite"]]]),
    apiRequests: new Map([[templatePage, new Set(["GET /teamwork/teamTemplates/{}/definitions/{}/teamDefinition"])],
      [livePage, new Set(["GET /teams/{}/channels/{}/planner/plans"])]]),
    models: new Map([[plan.id, {parent: "microsoft.graph.teamsChannelPlanner"}]]),
    resourcePages: new Map([
      ["beta:resources/teamtemplatedefinition.md", "Generic representation of a team template definition\n" +
        "Encoded64 of `templateId` + `audience` + `locale`\n|teamDefinition|[team](../resources/team.md)|"],
      ["beta:resources/teamstemplate.md", "even content that should be provisioned in a new team created using the template"],
      ["beta:resources/team.md", "Every team is associated with a [Microsoft 365 group]. The group has the same ID as the team"],
      ["beta:resources/channel.md", "Selective Planner services available to this channel. Currently, only shared channels are supported."],
      ["beta:resources/teamschannelplanner.md", "objects owned by the Teams channel. Currently, only shared channels are supported.\n" +
        "plans in the Planner Unified plans Graph API owned by the Teams channel."],
    ]),
  };
}

function result(row: Source, input: Omit<Evidence, "sources">) {
  const [decision] = eligibility({ ...input, sources: [row] });
  assert(decision?.sourceId === row.id);
  return decision;
}

test("shared channel Planner requires a provisioned team independently of the template permission", () => {
  const input = templateEvidence();
  const decision = result(plan, input);
  assert.equal(decision.kind, "excluded");
  assert(decision.evidence?.includes(templatePage) && decision.evidence.includes(livePage));
  for (const page of input.resourcePages.keys()) {
    const copy = templateEvidence();
    copy.resourcePages.delete(page);
    assert.throws(() => result(plan, copy), /resource evidence/);
  }
  input.models.set(plan.id, { parent: "microsoft.graph.team" });
  assert.throws(() => result(plan, input), /template owner/);
  for (const page of [templatePage, livePage]) {
    const changed = templateEvidence();
    changed.pageScopes.set(page, ["Group.Read.All"]);
    assert.throws(() => result(plan, changed), /permission evidence/);
    const removed = templateEvidence();
    removed.apiRequests.delete(page);
    assert.throws(() => result(plan, removed), /reference request/);
  }
});

test("preserve live selectors, creation, template layouts, possible initial content and contrary evidence", () => {
  const input = templateEvidence();
  for (const root of ["/teams/{team-id}", "/groups/{group-id}/team", "/me/joinedTeams/{team-id}",
    "/users/{user-id}/joinedTeams/{team-id}"]) {
    assert.equal(result({ ...plan, path: planPath.replace(templateRoot, root) }, input).kind, "pending");
  }
  for (const suffix of ["", "/channels", "/primaryChannel/tabs", "/primaryChannel/messages", "/installedApps",
    "/schedule", "/members", "/channels/{channel-id}/planner/plans/new"]) {
    assert.equal(result({ ...plan, topic: "Teams", path: templateRoot + suffix }, input).kind, "pending");
  }
  assert.equal(result({ ...plan, topic: "Teams", path: "/teams", method: "POST" }, input).kind, "pending");
  assert.equal(result({ ...plan, id: "beta:other", operationId: "other" }, input).kind, "pending");
  assert.equal(result({ ...plan, scopes: ["Tasks.Read"] }, input).kind, "pending");
  assert.equal(result({ ...plan, documentation: ["documented-template"] }, input).kind, "pending");
  input.apiRequests.set("beta:api/new.md", new Set(["GET /teamwork/teamTemplates/{}/definitions/{}/teamDefinition/channels/{}/planner/plans"]));
  assert.equal(result(plan, input).kind, "pending");
});
