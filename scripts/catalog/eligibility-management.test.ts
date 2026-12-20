import assert from "node:assert/strict";
import test from "node:test";
import { assertEligibleCounterparts } from "./eligibility.ts";
import { folderStream } from "./eligibility-folder.ts";
import { applicationGrant, assertGrantPages } from "./eligibility-grants.ts";
import { assertManagementPages, management } from "./eligibility-management.ts";
import type { Source } from "./families.ts";

function source(topic: string, method: string, path: string, operationId: string, version = "v1.0"): Extract<Source, { kind: "operation" }> {
  return { kind: "operation", topic, method, path, operationId, version, id: version + ":" + operationId, subgroup: "fixture",
    documentation: [], scopes: [], grouped: [], body: method === "POST", unusual: false, selector: path.split("/")[1] ?? "", parameters: [] };
}

test("only the folder's own file stream conflicts with its type", () => {
  const row = source("Files", "GET", "/drives/{drive-id}/root/content", "drives.GetRootContent");
  const page = "v1.0:api/driveitem-get-content.md";
  const type = "microsoft.graph.driveItem";
  const input = {
    sources: [row],
    models: new Map([[row.id, { parent: type }], ["v1.0:drives.GetRoot", { parent: "microsoft.graph.drive", response: type, target: type }]]),
    resourcePages: new Map([["v1.0:resources/drive.md", "The root folder of the drive. Read-only."],
      ["v1.0:resources/driveitem.md", "File metadata, if the item is a file. Folder metadata, if the item is a folder.\n" +
        "| content | Stream | The content stream, if the item represents a file."]]),
    pageScopes: new Map([[page, ["Files.Read", "Files.Read.All", "Files.ReadWrite", "Files.ReadWrite.All", "Sites.Read.All", "Sites.ReadWrite.All"]]]),
    apiRequests: new Map([[page, new Set(["GET /drives/{}/items/{}/content"])]]),
  };
  const none = new Set<string>();
  assert.equal(folderStream(row, input, none)?.kind, "excluded");
  assert.equal(folderStream(row, input, new Set(["v1.0 get /drives/{}/root/content"])), undefined);
  for (const changed of [{ method: "POST" }, { documentation: ["new"] }, { scopes: ["Files.Read"] },
    { path: "/drives/{drive-id}/root:/{path}:/content" }, { topic: "Teams" }, { version: "beta" }]) {
    assert.equal(folderStream({ ...row, ...changed }, input, none), undefined);
  }
  assert.equal(folderStream(source("Files", "GET", "/shares/{sharedDriveItem-id}/root/content", "shares.GetRootContent"), input, none), undefined);
  assert.throws(() => folderStream(row, { ...input, models: new Map() }, none), /folder stream owner/);
  input.resourcePages.set("v1.0:resources/driveitem.md", "| content | Stream | Files or folders.");
  assert.throws(() => folderStream(row, input, none), /stream facet/);
});

test("hub publication follows the precise named action and preserves site-local copies", () => {
  const row = source("SharePoint", "POST", "/groups/{group-id}/sites/{site-id}/contentTypes/{contentType-id}/publish",
    "groups.group.sites.site.contentTypes.contentType.publish");
  const key = "v1.0:api/contenttype-publish.md";
  const input = {
    sources: [row], operationEvidence: new Map([[row.id, { url: "https://learn.microsoft.com/graph/api/contenttype-publish?view=graph-rest-1.0" }]]),
    models: new Map([[row.id, { parent: "microsoft.graph.contentType" }]]),
    resourcePages: new Map([["v1.0:resources/contenttype.md", "Enforcing a content type means that the content type is applied to the lists in the enforced sites."]]),
    pageScopes: new Map([[key, ["Sites.FullControl.All"]]]), apiRequests: new Map([[key, new Set(["POST /sites/{}/contentTypes/{}/publish"])]]),
  };
  const none = new Set<string>();
  assert.equal(management(row, input, none)?.kind, "excluded");
  for (const task of ["isPublished()", "copyToDefaultContentLocation", "addCopyFromContentTypeHub", "addCopy"]) {
    assert.equal(management({ ...row, path: row.path.replace("publish", task) }, input, none), undefined);
  }
  assert.throws(() => management(row, { ...input, operationEvidence: new Map() }, none), /operation link/);
  assert.throws(() => management(row, { ...input, pageScopes: new Map() }, none), /permission evidence/);
  assert.throws(() => assertManagementPages("beta", new Map()), /management restriction/);
});

test("a generated tag member write needs explicit application-only evidence for that tag type", () => {
  const row = source("Teams", "POST", "/groups/{group-id}/team/channels/{channel-id}/tags/{teamworkChannelTag-id}/members",
    "groups.team.channels.tags.CreateMembers", "beta");
  const denial = "beta:api/teamworkchanneltag-post-members.md";
  const tag = "beta:api/channel-post-tags.md";
  const type = "microsoft.graph.teamworkTagMember";
  const input = {
    sources: [row], unsupported: new Set([denial]),
    models: new Map([[row.id, { parent: "microsoft.graph.teamworkChannelTag", request: type, response: type, target: type + "CollectionResponse" }]]),
    resourcePages: new Map([["beta:resources/teamworkchanneltag.md", "(../api/teamworkchanneltag-post-members.md)"]]),
    apiRequests: new Map([[denial, new Set(["POST /teams/{}/channels/{}/tags/{}/members"])], [tag, new Set(["POST /teams/{}/channels/{}/tags"])]]),
    pageScopes: new Map([[denial, []], [tag, ["TeamworkTag.ReadWrite"]]]),
  };
  const none = new Set<string>();
  assert.equal(management(row, input, none)?.kind, "excluded");
  assert.equal(management({ ...row, path: row.path.replace("teamworkChannelTag", "teamworkTag") }, input, none), undefined);
  assert.throws(() => management(row, { ...input, unsupported: new Set() }, none), /denial/);
  assert.throws(() => management(row, { ...input, models: new Map() }, none), /management parent/);
});

test("application grant creation preserves ordinary user sharing and permission review", () => {
  const row = source("SharePoint", "POST", "/groups/{group-id}/sites/{site-id}/permissions", "groups.sites.CreatePermissions");
  const type = "microsoft.graph.permission";
  const page = "v1.0:api/site-post-permissions.md";
  const input = {
    sources: [row], models: new Map([[row.id, { parent: "microsoft.graph.site", request: type, response: type, target: type + "CollectionResponse" }]]),
    resourcePages: new Map(), apiRequests: new Map([[page, new Set(["POST /sites/{}/permissions"])]]), pageScopes: new Map([[page, ["Sites.FullControl.All"]]]),
  };
  assert.equal(applicationGrant(row, input)?.kind, "excluded");
  for (const changed of [{ method: "GET" }, { method: "PATCH" }, { path: row.path.replace("permissions", "invite") },
    { path: row.path.replace("permissions", "createLink") }, { operationId: "other" }]) {
    assert.equal(applicationGrant({ ...row, ...changed }, input), undefined);
  }
  assert.throws(() => applicationGrant(row, { ...input, models: new Map() }), /grant target/);
  const operationEvidence = new Map([[row.id, { url: "https://learn.microsoft.com/graph/api/driveitem-invite?view=graph-rest-1.0" }]]);
  assert.throws(() => applicationGrant(row, { ...input, operationEvidence }), /grant reference/);
  assert.throws(() => assertGrantPages(new Map([["site-post-permissions", "Users can grant application permissions."]])), /application grant restriction/);
});

test("real file operations, folder lookups, assessment reads and alternatives must survive", () => {
  for (const [id, keep] of [
    ["beta:teams.channels.UpdateFilesFolderContentStream", ["teams.channels.GetFilesFolder", "drives.GetItemsContent",
      "drives.UpdateItemsContent", "drives.GetItemsContentStream"]],
    ["beta:sites.informationProtection.threatAssessmentRequests.DeleteResults", ["sites.informationProtection.threatAssessmentRequests.ListResults"]],
    ["beta:groups.team.channels.tags.CreateMembers", ["teams.channels.CreateTags"]],
    ["beta:drives.items.CreatePermissions", ["drives.drive.items.driveItem.invite"]],
  ] as const) {
    const excluded = { sourceId: id, kind: "excluded" };
    const tasks = keep.map(name => ({ sourceId: "beta:" + name, kind: "pending" }));
    assertEligibleCounterparts([excluded, ...tasks]);
    for (const task of tasks) {
      const rest = tasks.filter(d => d !== task);
      assert.throws(() => assertEligibleCounterparts([excluded, ...rest]), /missing user task/);
      assert.throws(() => assertEligibleCounterparts([excluded, ...rest, { ...task, kind: "excluded" }]), /missing user task/);
    }
  }
});
