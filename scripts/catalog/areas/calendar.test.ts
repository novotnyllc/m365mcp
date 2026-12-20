import assert from "node:assert/strict";
import test from "node:test";
import { classify, documentationSource } from "../families.ts";
import { reads } from "../../../packages/graph/src/reads/calendar.ts";
import { calendarMemberLookup, sharedCalendarReads } from "../../../packages/graph/src/reads/calendar-shared.ts";
import { trustedReads, verifyPrerequisites } from "../resolution.ts";
import { area, resolutions } from "./calendar.ts";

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
  assert.equal(lookup("GET /places/microsoft.graph.roomlist", "place-list")?.task, "list roomLists");
  assert.equal(lookup("GET /places/{}/microsoft.graph.roomlist/rooms", "place-list")?.target, "room list");
  assert.equal(lookup("GET /places/microsoft.graph.roomlistOther", "place-list"), undefined);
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

test("calendar proofs preserve user selectors, delegated scope and independent authority", () => {
  const transports = trustedReads(reads);
  assert.equal(transports.length, 30);
  assert.equal(new Set(resolutions.map(proof => proof.sourceId)).size, resolutions.length);
  for (const transport of transports) {
    const { path, method, id, operationId } = transport;
    if (id.startsWith("calendar.places.")) {
      assert.match(path, /^\/places\/microsoft\.graph\.(room|roomlist|workspace)$/);
      assert.equal(transport.scope, "Place.Read.All");
      assert.equal(operationId, "v1.0:api/place-list.md#GET " + path);
      assert.deepEqual(resolutions.filter(row => row.kind !== "excluded" && row.transportId === id)
        .map(row => [row.kind, row.sourceId]), [["omission", operationId], ["alternate", "beta:api/place-list.md#GET " + path]]);
      continue;
    }
    assert.match(path, /^\/me\//);
    assert.equal(lookup(method + " " + path)?.effect, "read");
    assert.equal(transport.authority, id);
    const shared = id === "calendar.shared.calendars";
    const attachments = /attachments$/i.test(id);
    assert.equal(transport.scope, id === "calendar.work.visibility" ? "MailboxSettings.Read" :
      attachments ? "Calendars.Read" : shared ? "Calendars.Read.Shared" :
      id.startsWith("calendar.work.") ? "Calendars.Read" : "Calendars.ReadBasic");
    assert.equal(transport.version, shared ? "beta" : "v1.0");
    assert.equal(method, id === "calendar.availability.schedule" ? "POST" : "GET");
    const proofs = resolutions.filter(row => row.kind !== "excluded" && row.kind !== "alias" && row.transportId === id);
    assert.equal(proofs.length, shared || id === "calendar.groups.calendars" || attachments ? 1 : 2);
    for (const row of proofs) {
      assert.ok(row.kind === "selected" || row.kind === "alternate");
      assert.equal(row.sourceId, row.version + ":" + operationId);
      assert.equal(row.kind, row.version === transport.version ? "selected" : "alternate");
      for (const key of ["target", "method", "path", "scope", "authority", "projection", "paging", "effect", "preconditions"] as const)
        assert.equal(row[key], transport[key]);
    }
  }
});

test("only the work plan reads have a signed-in-user alias and the wire remains fixed to me", () => {
  const aliases = resolutions.filter(row => row.kind === "alias");
  assert.equal(aliases.length, 6);
  for (const row of aliases) {
    assert.ok(row.kind === "alias");
    assert.match(row.transportId, /^calendar\.work\.(visibility|occurrences|recurrences)$/);
    assert.equal(row.target, "users");
    assert.match(row.path, /^\/users\/\{user-id\}\/settings\/workHoursAndLocations/);
    const anchor = resolutions.find(r => (r.kind === "selected" || r.kind === "alternate") &&
      r.version === row.version && r.transportId === row.transportId);
    assert.ok(anchor?.kind === (row.version === "v1.0" ? "selected" : "alternate"));
    assert.equal(anchor.path, row.path.replace("/users/{user-id}/", "/me/"));
    assert.equal(anchor.target, "me");
    for (const key of ["method", "scope", "documentation", "authority", "projection", "paging", "effect", "preconditions"] as const)
      assert.equal(row[key], anchor[key]);
  }
});

test("delegated primary calendar operations require the independent member lookup and both protected parents", () => {
  const delegated = trustedReads(sharedCalendarReads);
  assert.equal(delegated.length, 3);
  verifyPrerequisites(trustedReads([calendarMemberLookup, ...sharedCalendarReads]));
  assert.throws(() => verifyPrerequisites(delegated));
  for (const read of delegated) {
    assert.equal(read.version, "v1.0");
    assert.equal(read.authority, read.id);
    assert.equal(read.scope, "Calendars.Read.Shared");
    assert.equal(read.target, "users");
    assert.equal(read.method, "GET");
    assert.equal(lookup("GET " + read.path)?.effect, "read");
    const proof = resolutions.find(p => p.sourceId === "v1.0:" + read.operationId);
    assert.ok(proof?.kind === "selected");
    assert.equal(proof.transportId, read.id);
    assert.equal(proof.path, read.path);
    assert.equal(proof.preconditions, read.preconditions);
    const p = JSON.parse(read.preconditions);
    assert.equal(p.sharedResource, "calendar");
    assert.equal(p.sharedHelpers[0].authority, calendarMemberLookup.right.id);
    assert.deepEqual(p.consumes.userId.from, [calendarMemberLookup.right.id]);
    if (read.id !== "calendar.shared.primary") {
      assert.deepEqual(p.consumes.calendarId.parents, ["userId"]);
      assert.equal(p.sharedHelpers[1].authority, "calendar.shared.primary");
      assert.equal(p.sharedHelpers[1].consumer, read.operationId);
    }
    if (read.id === "calendar.shared.event") {
      assert.deepEqual(p.consumes.eventId.parents, ["userId", "calendarId"]);
      assert.deepEqual(p.consumes.eventId.from, ["calendar.shared.events"]);
    }
  }
});
