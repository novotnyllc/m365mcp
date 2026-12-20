import assert from "node:assert/strict";
import type { Action } from "./resolution-actions.ts";
import type { ChangeTransport } from "./resolution.ts";

const options = ["allowRecording", "allowTranscription", "recordAutomatically", "allowedPresenters"];

// Standalone meeting creation and organizer option changes only. Schedule edits and deletion
// stay pending because the pinned resource cannot tell a standalone meeting from a calendar one.
export function meetingProof(t: ChangeTransport): Action {
  const p = JSON.parse(t.preconditions);
  const create = p.meetingAction === "create";
  const reuse = p.meetingAction === "createOrGet";
  const fresh = create || reuse;
  assert((fresh || p.meetingAction === "options") && p.guard === "meeting" && t.authority === t.id &&
    t.id === (create ? "meetings.online.create" : reuse ? "meetings.online.createOrGet" : "meetings.online.options") &&
    t.version === "v1.0" && t.target === "me" &&
    t.scope === "OnlineMeetings.ReadWrite" && t.effect === "write" && t.paging === "single" && p.timeZone === "UTC" &&
    p.calendar === "none" && p.status === (fresh ? 201 : 200) && p.role === (fresh ? "owner" : "organizer") &&
    p.attendees === (fresh ? "none" : "unchanged") && p.requiresRights.length === 0, "invalid meeting authority");
  if (reuse) {
    assert(t.method === "POST" && t.path === "/me/onlineMeetings/createOrGet" && t.operationId === "me.onlineMeetings.createOrGet" &&
      t.documentation === "onlinemeeting-createorget" && !t.preflights.length && p.existing === 200 &&
      p.sealedResult === undefined, "invalid standalone meeting reuse");
    assert.deepEqual(p.fields, ["externalId", "subject", "startDateTime", "endDateTime"]);
    assert.deepEqual(p.consumes, {});
    assert.deepEqual(JSON.parse(t.projection), ["id", "externalId", "subject", "startDateTime", "endDateTime", "participants"]);
    return { topic: "Meetings", effect: "create or reuse", sourceId: "v1.0:me.onlineMeetings.createOrGet", checks: [] };
  }
  if (create) {
    assert(t.method === "POST" && t.path === "/me/onlineMeetings" && t.operationId === "me.CreateOnlineMeetings" &&
      t.documentation === "application-post-onlinemeetings" && !t.preflights.length, "invalid standalone meeting creation");
    assert.deepEqual(p.sealedResult, { kind: "meetings.online", consumer: "meetings.online.get", lifetime: 600_000 });
    assert.deepEqual(p.fields, ["subject", "startDateTime", "endDateTime"]);
    assert.deepEqual(p.consumes, {});
    assert.deepEqual(JSON.parse(t.projection), ["id", "subject", "startDateTime", "endDateTime", "participants"]);
    return { topic: "Meetings", effect: "create", sourceId: "v1.0:me.CreateOnlineMeetings", checks: [] };
  }
  const [get] = t.preflights;
  assert(t.method === "PATCH" && t.path === "/me/onlineMeetings/{onlineMeeting-id}" && t.operationId === "me.UpdateOnlineMeetings" &&
    p.sealedResult === undefined &&
    t.documentation === "onlinemeeting-update" && t.preflights.length === 1 && get && get.path === t.path &&
    get.method === "GET" && get.operationId === "me.GetOnlineMeetings" && get.scope === "OnlineMeetings.Read" &&
    get.documentation === "onlinemeeting-get", "invalid meeting option change");
  assert.deepEqual(p.fields, options);
  assert.deepEqual(p.ids, { "onlineMeeting-id": "meetingId" });
  assert.deepEqual(p.consumes, { meetingId: { kind: "meetings.online", from: ["meetings.online.find"] } });
  assert.deepEqual(JSON.parse(t.projection), ["id", ...options]);
  assert.deepEqual(JSON.parse(get.preconditions), { match: "meetingId", organizer: "signed-in user" });
  return { topic: "Meetings", effect: "update", sourceId: "v1.0:me.UpdateOnlineMeetings",
    checks: [{ sourceId: "v1.0:me.GetOnlineMeetings", scope: "OnlineMeetings.Read", documentation: "onlinemeeting-get" }] };
}
