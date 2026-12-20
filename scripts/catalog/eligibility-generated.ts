import assert from "node:assert/strict";
import type { Evidence, Source } from "./families.ts";
import { assertReadOnlyNavigation, targetSlug, type ReadOnlyNavigation } from "./eligibility-readonly.ts";
import { verifyRoutes } from "./eligibility-routes.ts";

// Only these typed routes were reviewed. The validator then independently
// checks the direct parent, target, property and full documented method set.
const routes = new Map<string, ReadOnlyNavigation>();
const meetings = new Map<string, string>();
const notes = new Map<string, string>();
const teams = new Map<string, string>();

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
    attendance("/solutions/virtualEvents/" + event + "/sessions/{virtualEventSession-id}/attendanceReports/{meetingAttendanceReport-id}");
  }

  for (const prefix of ["/me", "/users/{user-id}", "/groups/{group-id}", "/groups/{group-id}/sites/{site-id}", "/sites/{site-id}"]) {
    collection(notes, prefix + "/onenote", "onenote", "operations", "onenoteOperation", ["onenoteoperation-get"]);
    collection(notes, prefix + "/onenote", "onenote", "resources", "onenoteResource", ["resource-get"]);
  }

  // A Plan or Task details object supports in-place edits. Its generated
  // DELETE differs from deleting the task or plan. Preserve every PATCH.
  if (version !== "beta") continue;
  function details(base: string, parent: string, property: string, resource: string) {
    const slug = resource.toLowerCase();
    add(teams, "DELETE", base + "/" + property, { parent, property, resource, methods: [slug + "-get", slug + "-update"] });
  }
  const definition = "/teamTemplateDefinition/{teamTemplateDefinition-id}/teamDefinition";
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
verifyRoutes(teams, "7b203fcc7e2fa591ce35825d7e1126e21219a76545505450c2ba6047f044dbb8");

export function generatedMutation(row: Source, evidence: Evidence) {
  if (row.kind !== "operation" || !evidence.models || !evidence.resourcePages || !evidence.apiRequests) return;
  const rule = routes.get([row.version, row.kind, row.method, row.path].join(" "));
  if (!rule) return;
  assertReadOnlyNavigation(evidence, row, rule);
  const prefix = row.version + ":resources/";
  const pages = new Set([prefix + rule.parent.toLowerCase() + ".md", prefix + targetSlug(row.version, rule) + ".md"]);
  for (const method of rule.methods) pages.add(row.version + ":api/" + method + ".md");
  const name = rule.parent + "." + rule.property;
  return { kind: "excluded" as const, evidence: [...pages].join(", "),
    reason: name + " is read-only. The target's documented methods provide no " + row.method + " task for this generated route." };
}
