import assert from "node:assert/strict";
import type { Evidence, Source } from "./families.ts";
import { assertReadOnlyNavigation, inheritedOwner, targetSlug, type ReadOnlyNavigation } from "./eligibility-readonly.ts";
import { workbookMutation } from "./eligibility-workbook.ts";
import { verifyRoutes } from "./eligibility-routes.ts";

// Only these typed routes were reviewed. The validator then independently
// checks the direct parent, target, property and full documented method set.
const routes = new Map<string, ReadOnlyNavigation>();
const meetings = new Map<string, string>();
const notes = new Map<string, string>();
const containers = new Map<string, string>();
const calls = new Map<string, string>();
const teams = new Map<string, string>();
const sessions = new Map<string, string>();
const services = new Map<string, string>();
const planner = new Map<string, string>();

function mediaMethods(kind: "recording" | "transcript") {
  return ["onlinemeeting-list-" + kind + "s", "call" + kind + "-get", "call" + kind + "-delta",
    "onlinemeeting-getall" + kind + "s", "adhoccall-getall" + kind + "s"];
}

for (const version of ["v1.0", "beta"]) {
  function add(group: Map<string, string>, method: string, path: string, rule: ReadOnlyNavigation) {
    const key = version + " operation " + method + " " + path;
    assert(!routes.has(key), "duplicate read-only route");
    routes.set(key, rule);
    group.set(key, rule.parent + "." + rule.property);
  }

  function collection(group: Map<string, string>, base: string, parent: string, property: string, resource: string, methods: string[]) {
    const path = base + "/" + property;
    const rule = { parent, property, resource, methods };
    add(group, "POST", path, rule);
    const child = path + "/{" + resource + "-id}";
    for (const method of ["DELETE", "PATCH"]) add(group, method, child, rule);
    return child;
  }

  function attendance(base: string) {
    collection(meetings, base, "meetingAttendanceReport", "attendanceRecords", "attendanceRecord", ["attendancerecord-list"]);
  }

  function media(base: string, parent: string) {
    for (const kind of ["recording", "transcript"] as const) {
      const resource = kind === "recording" ? "callRecording" : "callTranscript";
      const methods = mediaMethods(kind);
      const item = collection(meetings, base, parent, kind + "s", resource, methods);
      for (const property of kind === "recording" ? ["content"] : ["content", "metadataContent"]) {
        for (const method of ["PUT", "DELETE"]) {
          add(meetings, method, item + "/" + property, { parent: resource, property, resource: "Stream", methods });
        }
      }
    }
  }

  for (const root of ["/me", "/users/{user-id}", "/communications", "/app"]) {
    if (root !== "/app") media(root + "/adhocCalls/{adhocCall-id}", "adhocCall");
    else if (version !== "beta") continue;
    const meeting = root + "/onlineMeetings/{onlineMeeting-id}";
    media(meeting, "onlineMeeting");
    const reports = collection(meetings, meeting, "onlineMeeting", "attendanceReports", "meetingAttendanceReport",
      ["meetingattendancereport-list", "meetingattendancereport-get"]);
    attendance(reports);
    if (version === "beta") attendance(meeting + "/meetingAttendanceReport");
  }
  for (const event of ["events/{virtualEvent-id}", "townhalls/{virtualEventTownhall-id}", "webinars/{virtualEventWebinar-id}"]) {
    const session = "/solutions/virtualEvents/" + event + "/sessions/{virtualEventSession-id}";
    attendance(collection(sessions, session, "virtualEventSession", "attendanceReports", "meetingAttendanceReport",
      ["meetingattendancereport-list", "meetingattendancereport-get"]));
  }

  for (const actor of ["/me", "/users/{user-id}"]) {
    collection(calls, actor, "user", "adhocCalls", "adhocCall", ["adhoccall-getallrecordings", "adhoccall-getalltranscripts"]);
  }

  function container(base: string, parent: string, property: string, resource: string, methods: string[]) {
    const path = base + "/" + property + (property === "onenote" ? "" : "/{" + resource + "-id}");
    for (const method of ["PATCH", "DELETE"]) add(containers, method, path, { parent, property, resource, methods });
    return path;
  }

  for (const prefix of ["/me", "/users/{user-id}", "/groups/{group-id}", "/groups/{group-id}/sites/{site-id}", "/sites/{site-id}"]) {
    const root = prefix + "/onenote";
    if (!prefix.includes("/sites/")) {
      container(prefix, prefix.startsWith("/groups/") ? "group" : "user", "onenote", "onenote",
        ["onenote-post-notebooks", "onenote-list-notebooks", "onenote-post-pages", "onenote-list-pages",
          "onenote-list-sectiongroups", "onenote-list-sections"]);
    }
    const notebook = container(root, "onenote", "notebooks", "notebook", [
      "notebook-get", "notebook-getrecentnotebooks", "notebook-getnotebookfromweburl", "notebook-post-sectiongroups",
      "notebook-list-sectiongroups", "notebook-post-sections", "notebook-list-sections", "notebook-copynotebook",
    ]);
    const sectionMethods = [version === "beta" ? "section-get" : "onenotesection-get", "section-post-pages",
      "section-list-pages", "section-copytonotebook", "section-copytosectiongroup"];
    for (const base of [root, notebook]) {
      const parent = base === root ? "onenote" : "notebook";
      const group = container(base, parent, "sectionGroups", "sectionGroup", [
        "sectiongroup-get", "sectiongroup-post-sectiongroups", "sectiongroup-list-sectiongroups",
        "sectiongroup-list-sections", "sectiongroup-post-sections",
      ]);
      container(base, parent, "sections", "onenoteSection", sectionMethods);
      container(group, "sectionGroup", "sections", "onenoteSection", sectionMethods);
    }
    collection(notes, prefix + "/onenote", "onenote", "operations", "onenoteOperation", ["onenoteoperation-get"]);
    collection(notes, prefix + "/onenote", "onenote", "resources", "onenoteResource", ["resource-get"]);
  }

  // These service entry points expose child collections. Preserve edits to
  // plans and tasks, item restores and booking transactions.
  function entry(group: Map<string, string>, base: string, parent: string, property: string, resource: string, methods: string[]) {
    for (const method of ["PATCH", "DELETE"]) add(group, method, base + "/" + property, { parent, property, resource, methods });
  }
  for (const path of ["containers", "deletedContainers"]) {
    entry(services, "/storage/fileStorage/" + path + "/{fileStorageContainer-id}", "fileStorageContainer",
      "recycleBin", "recycleBin", ["recyclebin-list-items"]);
  }
  for (const user of ["/me", "/users/{user-id}"]) {
    if (version === "beta") {
      entry(services, user, "user", "employeeExperience", "employeeExperienceUser", ["employeeexperienceuser-list-assignedroles"]);
      collection(services, user + "/analytics", "userAnalytics", "activityStatistics", "activityStatistics", ["activitystatistics-list"]);
    } else {
      entry(planner, user, "user", "planner", "plannerUser", ["planneruser-list-plans", "planneruser-list-tasks"]);
    }
  }

  // A Plan or Task details object supports in-place edits. Its generated
  // DELETE differs from deleting the task or plan. Preserve every PATCH.
  if (version !== "beta") continue;
  collection(services, "/groups/{group-id}", "group", "endpoints", "endpoint", ["group-list-endpoints", "endpoint-get"]);
  collection(services, "/solutions", "solutionsRoot", "bookingCurrencies", "bookingCurrency", ["bookingcurrency-list", "bookingcurrency-get"]);
  entry(planner, "/groups/{group-id}", "group", "planner", "plannerGroup", ["plannergroup-list-plans", "plannergroup-list-plans_v2"]);

  function details(base: string, parent: string, property: string, resource: string) {
    const slug = resource.toLowerCase();
    add(teams, "DELETE", base + "/" + property, { parent, property, resource, methods: [slug + "-get", slug + "-update"] });
  }
  const definition = "/teamTemplateDefinition/{teamTemplateDefinition-id}/teamDefinition";
  const channelPaths = ["/teamwork/deletedTeams/{deletedTeam-id}/channels/{channel-id}"];
  for (const team of ["/teams/{team-id}", "/groups/{group-id}/team", definition,
    "/teamwork/teamTemplates/{teamTemplate-id}/definitions/{teamTemplateDefinition-id}/teamDefinition"]) {
    channelPaths.push(team + "/channels/{channel-id}", team + "/primaryChannel");
  }
  for (const channel of channelPaths) {
    entry(planner, channel, "channel", "planner", "teamsChannelPlanner",
      ["teamschannelplanner-list-plans", "teamschannelplanner-list-plans_v2"]);
  }
  for (const channel of [definition + "/channels/{channel-id}", definition + "/primaryChannel",
    "/teamwork/deletedTeams/{deletedTeam-id}/channels/{channel-id}"]) {
    const plan = channel + "/planner/plans/{plannerPlan-id}";
    collection(teams, plan, "plannerPlan", "historyItems", "plannerHistoryItem", ["plannerplan-list-historyitems"]);
    details(plan, "plannerPlan", "details", "plannerPlanDetails");
    for (const parent of [plan, plan + "/buckets/{plannerBucket-id}"]) {
      const task = parent + "/tasks/{plannerTask-id}";
      details(task, "plannerTask", "details", "plannerTaskDetails");
      details(task, "plannerTask", "assignedToTaskBoardFormat", "plannerAssignedToTaskBoardTaskFormat");
      details(task, "plannerTask", "bucketTaskBoardFormat", "plannerBucketTaskBoardTaskFormat");
      details(task, "plannerTask", "progressTaskBoardFormat", "plannerProgressTaskBoardTaskFormat");
    }
  }
}

verifyRoutes(meetings, "cdc52efe420ad8bcf652571cf172d727e13f1b56f423e4346827ab5e20800bf5");
verifyRoutes(notes, "bc5335f06a6c13adfd6103f828f03ed3328573e0ba145a358c8473185d10f094");
verifyRoutes(calls, "fb02cfdbd011cdaffc9660f7907754c9a02019bfb52cfe002049a4ac21264945");
verifyRoutes(containers, "555e66cf0b7fd17825b2bce77e59068d1af3e4f88bf79ec07ce0bce00185e934");
verifyRoutes(sessions, "3295bc26bca053b37a7832fc092a6a44af06ba36b662518cc5c468edd0a45d7b");
verifyRoutes(services, "0a8c52b5d0cb850d637885543bfa98637d863a80e1bd9eff233c85fd9f907f2d");
verifyRoutes(planner, "158f798976e76240e2cf337f08a8e0537b11c19bd54e189a892b0e78df47cb60");
verifyRoutes(teams, "7b203fcc7e2fa591ce35825d7e1126e21219a76545505450c2ba6047f044dbb8");

export function generatedMutation(row: Source, evidence: Evidence) {
  if (row.kind !== "operation" || !evidence.models || !evidence.resourcePages || !evidence.apiRequests) return;
  const key = [row.version, row.kind, row.method, row.path].join(" ");
  const rule = routes.get(key) ?? workbookMutation(key);
  if (!rule) return;
  assertReadOnlyNavigation(evidence, row, rule);
  const prefix = row.version + ":resources/";
  const pages = new Set([prefix + rule.parent.toLowerCase() + ".md", prefix + targetSlug(row.version, rule) + ".md"]);
  const inherited = inheritedOwner(rule);
  if (inherited) pages.add(prefix + inherited + ".md");
  for (const method of rule.methods) pages.add(row.version + ":api/" + method + ".md");
  const name = rule.parent + "." + rule.property;
  return { kind: "excluded" as const, evidence: [...pages].join(", "),
    reason: name + " is read-only. The target's documented methods provide no " + row.method + " task for this generated route." };
}
