import assert from "node:assert/strict";
import { test } from "node:test";
import { scope } from "./scope.ts";

test("administrative exclusions require the exact service and navigation", () => {
  for (const path of [
    "/teamwork/devices/{id}", "/teamwork/teamsAppSettings", "/security/labels/retentionLabels",
    "/security/secureScores", "/external/authorizationSystems", "/external/industryData/sourceSystems",
    "/networkaccess", "/serviceprincipals(appId='{}')", "/copilot/reports/getMicrosoft365CopilotUserCountSummary()",
    "/users/01234567-abcd-abcd-abcd-0123456789ab/authentication/methods",
  ]) assert(scope(path).reason, path);
  for (const path of [
    "/teamwork/devicesPreview", "/security/labelsPreview", "/security/informationProtection",
    "/external/connections", "/users/{id}/joinedTeams", "/sites/{id}/lists", "/contacts/{id}",
    "/groups/{id}/members", "/me/settings", "/users/unknown/authentication", "/me/cloudLicensing/usageRights",
  ]) assert.equal(scope(path).reason, undefined, path);
});

test("topic corrections retain review for templates, alternate selectors and user-context data", () => {
  for (const [path, topic] of Object.entries({
    "/teamTemplateDefinition/{id}/teamDefinition/channels/{id}/planner": "Teams",
    "/teamwork/deletedTeams/{id}/channels/{id}/planner": "Teams",
    "/teams/{id}/channels/{id}/planner": "Tasks",
    "/me/tasks/lists": "Tasks",
    "/users/{id}/distributionLists": "People",
    "/me/contactfolders/{id}": "People",
    "/me/settings/workHoursAndLocations": "Calendar",
    "/communications/getPresencesByUserId": "Teams",
    "/copilot/conversations/{id}/messages": "Cross-workload review",
    "/solutions/bookingBusinesses/{id}/calendarView": "Cross-workload review",
    "/me/employeeExperience/assignedRoles/{id}/members/{id}/user/mailboxSettings": "Cross-workload review",
    "/me/drive/items/{id}/workbook": "Excel",
    "/drives/{id}/items/{id}/workbook": "Excel",
  })) {
    assert.equal(scope(path).topic, topic, path);
    assert.equal(scope(path).reason, undefined, path);
  }
});
