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

const root = "/storage/fileStorage";
const embeddedType = "beta:resources/filestoragecontainertype.md";
const createType = "beta:api/filestorage-post-containertypes.md";
const typePath = root + "/containerTypes";
const create = operation("Files", "storage.fileStorage.CreateContainerTypes", typePath, "POST");

function storageEvidence() {
  return {
    pageScopes: new Map([[createType, ["FileStorageContainerType.Manage.All"]]]),
    apiRequests: new Map([[createType, new Set(["POST " + typePath])]]),
    models: new Map([[create.id, {parent: "microsoft.graph.fileStorage"}]]),
    resourcePages: new Map([[embeddedType, "Associates a SharePoint Embedded application. " +
      "A container type defines settings, access privileges, and billing accountability."]]),
  };
}

test("Embedded type administration requires the exact resource and permission reference", () => {
  const input = storageEvidence();
  const linked = { ...create, documentation: ["filestorage-post-containertypes"], scopes: ["FileStorageContainerType.Manage.All"] };
  const decision = result(linked, input);
  assert.equal(decision.kind, "excluded");
  assert(decision.evidence?.includes(embeddedType) && decision.evidence.includes(createType));
  assert.throws(() => result({ ...linked, scopes: ["Files.Read"] }, input), /Embedded scopes/);
  assert.throws(() => result({ ...linked, documentation: ["other"] }, input), /reference request/);
  assert.throws(() => result(linked, { ...input, resourcePages: new Map() }), /resource evidence/);
  assert.throws(() => result(linked, { ...input, models: new Map() }), /Embedded owner/);
  assert.throws(() => result(linked, { ...input, pageScopes: new Map() }), /permission evidence/);
});

test("keep Embedded item recovery and access, OneDrive, site and unreviewed operations separate", () => {
  const input = storageEvidence();
  const container = root + "/containers/{fileStorageContainer-id}";
  for (const path of ["/drives/{drive-id}/root/children", "/me/drive/items", "/sites/{site-id}/columns",
    container + "/permissions", container + "/columns", container + "/sharePointGroups", container + "/drive",
    container + "/recycleBin/items/restore", container + "/customProperties", typePath + "/unknown"]) {
    assert.equal(result({ ...create, path }, input).kind, "pending");
  }
  assert.equal(result({ ...create, method: "PUT" }, input).kind, "pending");
});

test("only a reviewed Embedded recycle bin retention request changes policy", () => {
  const input = storageEvidence();
  const slug = "filestoragecontainer-update-recyclebinsettings";
  const page = "beta:api/" + slug + ".md";
  const path = root + "/containers/{}/recycleBin/settings";
  const request = "PATCH " + path;
  const scopes = ["FileStorageContainer.Selected"];
  const row: Source = { id: page + "#" + request, kind: "documentation", request, documentation: slug, version: "beta",
    method: "PATCH", path, topic: "Files", subgroup: "example", scopes };
  input.resourcePages.set("beta:resources/filestoragecontainer.md",
    "Each container must have only one container type. Users access them via an application.");
  input.resourcePages.set("beta:resources/recyclebinsettings.md", "Recycle bin retention period override in days for deleted content.");
  input.apiRequests.set(page, new Set([request]));
  input.pageScopes.set(page, scopes);
  assert.equal(result(row, input).kind, "excluded");
  assert.equal(result({ ...row, id: "beta:api/other.md#" + request, documentation: "other" }, input).kind, "pending");
  input.apiRequests.get(page)?.clear();
  assert.throws(() => result(row, input), /reference request/);
});

test("the stable store-specific set restriction cannot exclude group lists, beta or vocabulary changes", () => {
  const path = "/sites/{site-id}/termStore/sets/$count";
  const operationId = "sites.termStore.sets.GetCount-dbcc";
  const row = { ...operation("SharePoint", operationId, path), version: "v1.0", id: "v1.0:" + operationId };
  const set = "v1.0:api/termstore-set-get.md";
  const group = "v1.0:api/termstore-group-list-sets.md";
  const scopes = ["TermStore.Read.All", "TermStore.ReadWrite.All"];
  const input = {
    resourcePages: new Map([["v1.0:resources/termstore-store.md", "This relationship can only be used to load a specific term set."]]),
    models: new Map([[row.id, {parent: "microsoft.graph.termStore.setCollectionResponse"}]]),
    pageScopes: new Map([[set, scopes], [group, scopes]]),
    apiRequests: new Map([[set, new Set(["GET /sites/{}/termStore/sets/{}"])],
      [group, new Set(["GET /sites/{}/termStore/groups/{}/sets"])]]),
  };
  assert.equal(result(row, input).kind, "excluded");
  assert.equal(result(operation("SharePoint", operationId, path), input).kind, "pending");
  for (const suffix of ["/groups/{group-id}/sets", "/groups/{group-id}/sets/$count", "/sets/{set-id}", "/sets/{set-id}/terms"]) {
    assert.equal(result({ ...row, path: "/sites/{site-id}/termStore" + suffix }, input).kind, "pending");
  }
  for (const method of ["POST", "PATCH", "DELETE"]) {
    assert.equal(result({ ...row, method, path: "/sites/{site-id}/termStore/sets/{set-id}/terms/{term-id}" }, input).kind, "pending");
  }
  assert.throws(() => result(row, { ...input, resourcePages: new Map() }), /resource evidence/);
  assert.throws(() => result(row, { ...input, apiRequests: new Map() }), /reference request/);
});

test("provisioning and migration validate their own Embedded service and exact parent model", () => {
  const input = storageEvidence();
  const containerPath = root + "/deletedContainers/{fileStorageContainer-id}";
  const activation = operation("Files", "storage.fileStorage.deletedContainers.fileStorageContainer.activate",
    containerPath + "/activate", "POST");
  const progress = operation("Files", "storage.fileStorage.deletedContainers.migrationJobs.ListProgressEvents",
    containerPath + "/migrationJobs/{sharePointMigrationJob-id}/progressEvents");
  input.models.set(activation.id, { parent: "microsoft.graph.fileStorageContainer" });
  input.models.set(progress.id, { parent: "microsoft.graph.sharePointMigrationJob" });
  input.resourcePages.set("beta:resources/filestorage.md",
    "The collection of active **fileStorageContainer** resources. The collection of deleted **fileStorageContainer** resources.");
  input.resourcePages.set("beta:resources/filestoragecontainer.md",
    "Each container must have only one container type. Users access them via an application. " +
    "Containers are created as inactive and require activation. Indicates the lock state. " +
    "The collection of **sharePointMigrationJob** objects local to the container.");
  input.resourcePages.set("beta:resources/filestoragecontainertyperegistration.md", "This registration is required to be able to create [containers]");
  input.resourcePages.set("beta:resources/sharepointmigrationjob.md", "A migration import job moves content to SharePoint. " +
    "A collection of migration events that reflects the job status changes.");
  for (const [row, slug, suffix] of [
    [progress, "filestoragecontainer-post-migrationjobs", "/containers/{}/migrationJobs"],
    [activation, "filestoragecontainer-post", "/containers"],
  ] as const) {
    const page = "beta:api/" + slug + ".md";
    input.pageScopes.set(page, ["FileStorageContainer.Selected"]);
    input.apiRequests.set(page, new Set(["POST " + root + suffix]));
    const decision = result(row, input);
    assert(decision.kind === "excluded" && decision.evidence?.includes(page));
    input.apiRequests.delete(page);
    assert.throws(() => result(row, input), /reference request/);
  }
});
