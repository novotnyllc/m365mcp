import assert from "node:assert/strict";
import test from "node:test";
import { classify, documentationSource } from "../families.ts";
import { area } from "./calendar.ts";

function lookup(request: string, slug = "example") {
  return classify(area, documentationSource("v1.0", slug, [], { request, topic: "Calendar", subgroup: "calendar" }));
}

test("calendar ownership and navigation remain separate throughout review", () => {
  const targets = ["/me", "/users/{}", "/groups/{}"].flatMap(owner =>
    ["", "/calendar", "/calendars/{calendar-id}", "/calendarGroups/{}/calendars/{}"].map(path => {
      const decision = lookup("GET " + owner + path + "/events/{event-id}/instances");
      assert.equal(decision?.effect, "read");
      return decision.target;
    }));
  assert.equal(new Set(targets).size, targets.length);
});

test("availability, invitations and permission changes carry distinct consequences", () => {
  assert.equal(lookup("POST /me/calendar/getSchedule")?.effect, "read");
  assert.equal(lookup("POST /me/findMeetingTimes")?.effect, "read");
  assert.equal(lookup("POST /me/findMeetingLocations")?.status, "review");
  assert.equal(lookup("POST /me/calendar/calendarPermissions")?.effect, "share and potentially notify");
  assert.equal(lookup("DELETE /users/{}/events/{}/calendar/calendarPermissions/{}")?.effect, "revoke sharing");
  assert.equal(lookup("POST /me/events/{}/cancel")?.effect, "cancel and notify");
  assert.equal(lookup("POST /me/events/{}/forward")?.effect, "send and notify");
  assert.equal(lookup("POST /me/events/{}/decline")?.effect, "respond and potentially notify");
  assert.equal(lookup("POST /users/{}/messages/{}/event/calendar/events/{}/permanentDelete")?.effect, "permanent delete");
  assert.equal(lookup("DELETE /groups/{}/calendar/events/{}/")?.effect, "delete and potentially notify");
});

test("places templates preserve page meaning and nested map targets", () => {
  assert.equal(lookup("GET /places/{}", "place-list")?.task, "list places by type");
  assert.equal(lookup("GET /places/{}", "place-get")?.task, "get place");
  assert.equal(lookup("PATCH /places/{}/graph.building/map/levels/{}/fixtures/{}")?.task, "update fixture");
  assert.equal(lookup("POST /places/{}/graph.roomList/workspaces/{}/checkIns")?.target, "room list workspace");
  assert.equal(lookup("POST /me/settings/workHoursAndLocations/occurrences/setCurrentLocation")?.effect, "publish location");
});

test("new methods, actions and selectors require review", () => {
  for (const request of ["PUT /me/events/{}", "POST /me/calendarView", "POST /me/events/{}/send",
    "GET /me/events/{}/attachments/{}/unknown", "GET /sites/{}/events", "GET /places/{}/graph.campus", "unknown"])
    assert.equal(lookup(request), undefined);
});
