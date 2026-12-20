import assert from "node:assert/strict";
import test from "node:test";
import type { Evidence, Source } from "./families.ts";
import { eligibility } from "./eligibility.ts";
import { assertReadOnlyNavigation } from "./eligibility-readonly.ts";

const expected = { parent: "plannerTask", property: "details", resource: "plannerTaskDetails",
  methods: ["plannertaskdetails-get", "plannertaskdetails-update"] };
const row: Extract<Source, { kind: "operation" }> = {
  version: "beta", id: "beta:remove", operationId: "remove", kind: "operation", topic: "Tasks", subgroup: "planner",
  path: "/groups/{group-id}/planner/plans/{plannerPlan-id}/tasks/{plannerTask-id}/details", method: "DELETE",
  body: false, grouped: [], parameters: [], scopes: [], documentation: [], selector: "groups", unusual: false,
};
const model = { parent: "microsoft.graph.plannerTask", target: "microsoft.graph.plannerTaskDetails" };
const owner = "## Relationships\n|details|[plannerTaskDetails](plannertaskdetails.md)| Read-only. Nullable.|";
const table = "## Methods\n| Method | Return type | Description |\n|:--|:--|:--|\n";
const page = table + expected.methods.map(slug => "|[Method](../api/" + slug + ".md)|Details|Details.|").join("\n");
const read = "beta:api/plannertaskdetails-get.md";
const update = "beta:api/plannertaskdetails-update.md";

function evidence(parent = owner, target = page) {
  return {
    sources: [row], models: new Map([[row.id, model]]), pageScopes: new Map(),
    resourcePages: new Map([["beta:resources/plannertask.md", parent], ["beta:resources/plannertaskdetails.md", target]]),
    apiRequests: new Map([[read, new Set(["GET /planner/tasks/{}/details"])], [update, new Set(["PATCH /planner/tasks/{}/details"])]]),
  } satisfies Evidence;
}

test("a read-only relationship requires matching parent and target models, methods and request evidence", () => {
  const input = evidence();
  assertReadOnlyNavigation(input, row, expected);
  for (const change of [{ method: "GET" }, { path: "/me/planner/tasks/{plannerTask-id}/other" },
    { documentation: ["update"] }, { scopes: ["Tasks.ReadWrite"] }, { body: true }]) {
    assert.throws(() => assertReadOnlyNavigation(input, { ...row, ...change }, expected));
  }
  for (const change of [{ target: "microsoft.graph.other" }, { parent: "microsoft.graph.other" }]) {
    assert.throws(() => assertReadOnlyNavigation({ ...input, models: new Map([[row.id, { ...model, ...change }]]) }, row, expected));
  }
  const operationEvidence = new Map([[row.id, { url: "https://learn.microsoft.com/graph/api/other" }]]);
  assert.throws(() => assertReadOnlyNavigation({ ...input, operationEvidence }, row, expected));
  for (const modified of [evidence(owner.replace("Read-only.", "Writable.")), evidence(owner.replace("plannerTaskDetails", "other")),
    evidence(owner.replace("details|", "other|")), evidence(owner, page + "\n|[Delete](../api/delete.md)|None|Delete.|"),
    evidence(owner, page + "\n|Unknown operation|None|Delete.|"), evidence(owner, table)]) {
    assert.throws(() => assertReadOnlyNavigation(modified, row, expected));
  }
  input.apiRequests.delete(read);
  assert.throws(() => assertReadOnlyNavigation(input, row, expected), /missing method/);
});

test("supported edits and contradictory templates block the generated deletion proof", () => {
  const input = evidence();
  const edit = { ...row, method: "PATCH", body: true };
  const models = new Map([[row.id, { ...model, request: model.target, response: model.target }]]);
  assert.throws(() => assertReadOnlyNavigation({ ...input, models }, edit, expected), /conflicting target method/);
  input.apiRequests.set("beta:api/another.md", new Set(["DELETE /planner/tasks/{}/details"]));
  assert.throws(() => assertReadOnlyNavigation(input, row, expected), /contrary request/);
});

test("a history collection needs a typed item, matching collection shape and a list-only method table", () => {
  const history = { parent: "plannerPlan", property: "historyItems", resource: "plannerHistoryItem",
    methods: ["plannerplan-list-historyitems"] };
  const create = { ...row, method: "POST", body: true, path: "/planner/plans/{plannerPlan-id}/historyItems" };
  const type = "microsoft.graph.plannerHistoryItem";
  const info = { parent: "microsoft.graph.plannerPlan", target: type + "CollectionResponse", request: type, response: type };
  const input = {
    sources: [create], models: new Map([[row.id, info]]), pageScopes: new Map(),
    resourcePages: new Map([
      ["beta:resources/plannerplan.md", "## Relationships\n|historyItems|[plannerHistoryItem](../resources/plannerhistoryitem.md) collection|Read-only.|"],
      ["beta:resources/plannerhistoryitem.md", table + "|[List](../api/plannerplan-list-historyitems.md)|History|List.|"],
    ]),
    apiRequests: new Map([["beta:api/plannerplan-list-historyitems.md", new Set(["GET /planner/plans/{}/historyItems"])]]),
  };
  assertReadOnlyNavigation(input, create, history);
  for (const change of [{ target: type }, { request: "microsoft.graph.other" }, { response: "microsoft.graph.other" }]) {
    input.models.set(row.id, { ...info, ...change });
    assert.throws(() => assertReadOnlyNavigation(input, create, history), /target model/);
  }
});

test("only the reviewed Teams details deletion is blocked, preserving Planner edits and task removal", () => {
  const task = "/teamTemplateDefinition/{teamTemplateDefinition-id}/teamDefinition/primaryChannel/planner/plans/{plannerPlan-id}/tasks/{plannerTask-id}";
  const generated = { ...row, topic: "Teams", path: task + "/details" };
  const input = evidence();
  const [decision] = eligibility({ ...input, sources: [generated] });
  assert.equal(decision?.kind, "excluded");
  assert.equal(decision?.evidence, ["beta:resources/plannertask.md", "beta:resources/plannertaskdetails.md", read, update].join(", "));
  for (const change of [{ method: "PATCH" }, { method: "GET" }, { path: task }, { path: task + "/comments" }]) {
    assert.equal(eligibility({ ...input, sources: [{ ...generated, ...change }] })[0]?.kind, "pending");
  }
});

test("OneNote v1 resource evidence uses its versioned page and preserves binary reads", () => {
  const source = { ...row, version: "v1.0", id: "v1.0:remove", topic: "OneNote", path: "/me/onenote/resources/{onenoteResource-id}" };
  const input = {
    sources: [source], pageScopes: new Map(),
    models: new Map([[source.id, { target: "microsoft.graph.onenoteResource", parent: "microsoft.graph.onenote" }]]),
    resourcePages: new Map([
      ["v1.0:resources/onenote.md", "## Relationships\n|resources|[onenoteResource](resource.md) collection|Read-only.|"],
      ["v1.0:resources/resource.md", table + "|[Get](../api/resource-get.md)|Stream|Get content.|\n<!-- annotation -->"],
    ]),
    apiRequests: new Map([["v1.0:api/resource-get.md", new Set(["GET /me/onenote/resources/{}/content"])]]),
  };
  assert.equal(eligibility(input)[0]?.kind, "excluded");
  const readContent = { ...source, path: source.path + "/content", method: "GET" };
  assert.equal(eligibility({ ...input, sources: [readContent] })[0]?.kind, "pending");
  input.resourcePages.delete("v1.0:resources/resource.md");
  assert.throws(() => eligibility(input), /resource evidence/);
});

test("a transcript stream proof checks the read-only property, parent and exact method list", () => {
  const path = "/me/onlineMeetings/{onlineMeeting-id}/transcripts/{callTranscript-id}/content";
  const source = { ...row, path, topic: "Meetings", body: true, method: "PUT" };
  const slugs = ["onlinemeeting-list-transcripts", "calltranscript-get", "calltranscript-delta",
    "onlinemeeting-getalltranscripts", "adhoccall-getalltranscripts"];
  const methods = table + slugs.map(name => "|[Get](../api/" + name + ".md)|Transcript|Read.|").join("\n");
  const page = "## Properties\n|content|Stream|The content of the transcript. Read-only.|\n" + methods;
  const key = "beta:resources/calltranscript.md";
  const parent = "microsoft.graph.callTranscript";
  const input = {
    sources: [source], models: new Map([[source.id, { parent, response: parent }]]), pageScopes: new Map(),
    resourcePages: new Map([[key, page]]),
    apiRequests: new Map(slugs.map(name => ["beta:api/" + name + ".md", new Set(["GET /me/onlineMeetings/{}/transcripts"])])),
  };
  assert.equal(eligibility(input)[0]?.kind, "excluded");
  for (const change of [{ path: path + "/other" }, { method: "GET" }, { path: "/me/drive/items/{driveItem-id}/content" }]) {
    assert.equal(eligibility({ ...input, sources: [{ ...source, ...change }] })[0]?.kind, "pending");
  }
  input.resourcePages.set(key, page.replace("Read-only.", "Editable."));
  assert.throws(() => eligibility(input), /read-only/);
  input.resourcePages.set(key, page);
  input.apiRequests.set("beta:api/new-method.md", new Set(["PUT /users/{}/onlineMeetings/{}/transcripts/{}/content"]));
  assert.throws(() => eligibility(input), /contrary request/);
});

test("documented OneNote child posts cannot justify a container edit or disappear from review", () => {
  const prefix = "/me/onenote/notebooks/{notebook-id}";
  const source = { ...row, topic: "OneNote", path: prefix + "/sections/{onenoteSection-id}" };
  const slugs = ["section-get", "section-post-pages", "section-list-pages", "section-copytonotebook", "section-copytosectiongroup"];
  const methods = table + slugs.map(name => "|[Method](../api/" + name + ".md)|Section|Task.|").join("\n");
  const page = "beta:api/section-post-pages.md";
  const input = {
    sources: [source], pageScopes: new Map(),
    models: new Map([[source.id, { parent: "microsoft.graph.notebook", target: "microsoft.graph.onenoteSection" }]]),
    resourcePages: new Map([
      ["beta:resources/notebook.md", "## Relationships\n|sections|[onenoteSection](onenotesection.md) collection|Read-only.|"],
      ["beta:resources/onenotesection.md", methods],
    ]),
    apiRequests: new Map([
      ["beta:api/section-get.md", new Set(["GET /me/onenote/sections/{}"])],
      ["beta:api/section-list-pages.md", new Set(["GET /me/onenote/sections/{}/pages"])],
      [page, new Set(["POST /me/onenote/sections/{}/pages"])],
      ["beta:api/section-copytonotebook.md", new Set(["POST /me/onenote/sections/{}/copyToNotebook"])],
      ["beta:api/section-copytosectiongroup.md", new Set(["POST /me/onenote/sections/{}/copyToSectionGroup"])],
    ]),
  };
  assert.equal(eligibility(input)[0]?.kind, "excluded");
  for (const change of [{ method: "POST", path: prefix + "/sections" }, { method: "POST", path: source.path + "/pages" },
    { method: "POST", path: source.path + "/copyToNotebook" }, { method: "DELETE", path: "/me/onenote/pages/{onenotePage-id}" }]) {
    assert.equal(eligibility({ ...input, sources: [{ ...source, ...change }] })[0]?.kind, "pending");
  }
  input.apiRequests.set(page, new Set(["POST /me/onenote/sections"]));
  assert.throws(() => eligibility(input), /changed documented child action/);
});

const workbook = "/drives/{drive-id}/items/{driveItem-id}/workbook";

test("a chart component must explicitly declare no methods before excluding generated object writes", () => {
  const path = workbook + "/worksheets/{workbookWorksheet-id}/charts/{workbookChart-id}/axes";
  const source = { ...row, path, topic: "Excel" };
  const page = "beta:resources/workbookchartaxes.md";
  const input = {
    sources: [source], pageScopes: new Map(),
    models: new Map([[source.id, { parent: "microsoft.graph.workbookChart", target: "microsoft.graph.workbookChartAxes" }]]),
    resourcePages: new Map([
      ["beta:resources/workbookchart.md", "## Relationships\n|axes|[workbookChartAxes](workbookchartaxes.md)|Read-only.|"],
      [page, "## Methods\nNone\n## Relationships\n|categoryAxis|Axis|Read-only.|"],
    ]),
    apiRequests: new Map([[read, new Set(["GET /me/drive/items/{}/workbook/worksheets/{}/charts/{}/axes/categoryAxis"])]]),
  };
  assert.equal(eligibility(input)[0]?.kind, "excluded");
  for (const change of [{ method: "GET" }, { path: path + "/categoryAxis", method: "PATCH" }]) {
    assert.equal(eligibility({ ...input, sources: [{ ...source, ...change }] })[0]?.kind, "pending");
  }
  for (const changed of ["## Methods\n", "## Methods\n|[Update](../api/axes-update.md)|Axis|Edit.|", "## Properties\nNone"]) {
    input.resourcePages.set(page, changed);
    assert.throws(() => eligibility(input), /Methods|chart methods/);
  }
});

test("range sort requires the corroborated range owner and preserves the documented apply operation", () => {
  const path = workbook + "/worksheets/{workbookWorksheet-id}/usedRange()/sort";
  const source = { ...row, path, topic: "Excel", body: true, method: "PATCH" };
  const target = "microsoft.graph.workbookRangeSort";
  const schema = { request: target, response: target, target };
  const api = "beta:api/rangesort-apply.md";
  const input = {
    sources: [source], pageScopes: new Map(),
    models: new Map([[source.id, { ...schema, propertyOwner: "microsoft.graph.workbookRange" }]]),
    resourcePages: new Map([
      ["beta:resources/workbookrange.md", "## Relationships\n|sort|[workbookRangeSort](workbookrangesort.md)|Read-only.|"],
      ["beta:resources/workbookrangesort.md", table + "|[Apply](../api/rangesort-apply.md)|None|Sort.|"],
    ]),
    apiRequests: new Map([[api, new Set(["POST /me/drive/items/{}/workbook/worksheets/{}/usedRange/sort/apply"])]]),
  };
  assert.equal(eligibility(input)[0]?.kind, "excluded");
  assert.throws(() => eligibility({ ...input, models: new Map([[source.id, schema]]) }), /navigation parent/);
  for (const change of [{ path: path + "/apply", method: "POST" }, { path: path.replace("/sort", "/format") }]) {
    assert.equal(eligibility({ ...input, sources: [{ ...source, ...change }] })[0]?.kind, "pending");
  }
  input.apiRequests.set(api, new Set(["POST /me/drive/items/{}/workbook/worksheets/{}/usedRange/sort"]));
  assert.throws(() => eligibility(input), /child action/);
});

test("a session report requires both documented inheritance and the base read-only declaration", () => {
  const path = "/solutions/virtualEvents/webinars/{virtualEventWebinar-id}/sessions/{virtualEventSession-id}/attendanceReports";
  const source = { ...row, topic: "Meetings", path, method: "POST", body: true };
  const parent = "beta:resources/virtualeventsession.md";
  const base = "beta:resources/onlinemeetingbase.md";
  const type = "microsoft.graph.meetingAttendanceReport";
  const reference = "[onlineMeetingBase](../resources/onlinemeetingbase.md).";
  const props = "## Relationships\n|attendanceReports|[meetingAttendanceReport](../resources/meetingattendancereport.md) collection|";
  const basePage = props + "The attendance reports of an online meeting. Read-only.|";
  const input = {
    sources: [source], pageScopes: new Map(),
    models: new Map([[source.id, { parent: "microsoft.graph.virtualEventSession", request: type, response: type, target: type + "CollectionResponse" }]]),
    resourcePages: new Map([
      [parent, "Inherits from " + reference + "\n" + props + "Attendance reports of this virtual event session. Inherited from " + reference + "|"],
      [base, basePage],
      ["beta:resources/meetingattendancereport.md", table + "|[List](../api/meetingattendancereport-list.md)|Reports|List.|\n" +
        "|[Get](../api/meetingattendancereport-get.md)|Report|Get.|"],
    ]),
    apiRequests: new Map([
      ["beta:api/meetingattendancereport-list.md", new Set(["GET /me/onlineMeetings/{}/attendanceReports"])],
      ["beta:api/meetingattendancereport-get.md", new Set(["GET /me/onlineMeetings/{}/attendanceReports/{}"])],
    ]),
  };
  const [decision] = eligibility(input);
  assert.equal(decision?.kind, "excluded");
  assert(decision?.evidence?.includes(base));
  input.resourcePages.set(base, basePage.replace("Read-only.", "Writable."));
  assert.throws(() => eligibility(input), /read-only/);
  input.resourcePages.set(base, basePage);
  input.resourcePages.set(parent, props + "Reports.|");
  assert.throws(() => eligibility(input), /inheritance/);
});
