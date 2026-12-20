import { noteLocationEvidence } from "./resolution-onenote-locations.ts";
import { libraryEvidence } from "./resolution-libraries.ts";
import assert from "node:assert/strict";
import { photoSpecs, photoSize } from "../../packages/graph/src/people-photo.ts";
import { groupCalendarSpecs } from "../../packages/graph/src/calendar-group.ts";
import { groupDirectorySpecs, groupMailSpecs } from "../../packages/graph/src/group-mail.ts";
import type { sharedMailEvidence } from "./resolution-shared-mail.ts";

const authority = "mail.groups.memberships";
const selected = "v1.0:me.ListMemberOf";
const scope = "GroupMember.Read.All";
const [issuer, ...mail] = groupMailSpecs();
const planner = {
  op: "tasks.planner.membershipPlans", version: "beta", path: "/groups/{group-id}/planner/plans",
  scope: "Tasks.Read", operationId: "groups.planner.ListPlans", documentation: "plannergroup-list-plans",
  args: { groupId: "guid" }, ids: { "group-id": "groupId" }, paging: "page",
  fields: { title: "string", createdDateTime: { nullable: "string" } },
  consumes: { groupId: { kind: "mail.group", from: [authority] } }, matchArgs: { "container.containerId": "groupId" },
};
const consumers = [...mail, ...groupDirectorySpecs(), ...groupCalendarSpecs(), planner, ...photoSpecs().filter(route => route.topic === "people.groups")];

// Direct membership can establish the group selector only. Each child still
// needs an independent source, grant, parent chain and projection.
export const membershipEvidence: typeof sharedMailEvidence = (t, source, registry, lookup, pages) => {
  const notes = noteLocationEvidence(t, source, registry, lookup, pages);
  if (notes) return notes;
  const library = libraryEvidence(t, source, registry, lookup, pages);
  if (library) return library;
  const p = JSON.parse(t.preconditions);
  const route = consumers.find(s => s.op === t.id);
  if (!route && t.id !== authority) {
    assert(!p.groupMail && !p.groupMailSelect && !p.groupMailHelpers && p.produces?.kind !== "mail.group" &&
      p.consumes?.groupId?.kind !== "mail.group", "unexpected direct membership access");
    return;
  }
  assert(t.authority === t.id && t.method === "GET" && t.effect === "read" && p.groupMail === true);
  const direct = lookup(selected);
  assert(direct?.group.status === "review" && direct.group.effect === "read" && direct.source.kind === "operation" &&
    direct.source.id === selected && direct.source.method === "GET" && direct.source.path === "/me/memberOf" &&
    direct.source.documentation.includes("user-list-memberof") && direct.source.scopes.includes(scope) &&
    pages.get("v1.0:api/user-list-memberof.md")?.includes(scope), "missing direct membership evidence");
  if (!route) {
    assert(source.id === selected && t.scope === scope && t.path === issuer.path && t.version === "v1.0" &&
      t.target === "me" && t.documentation === issuer.documentation && t.paging === "page" && t.operationId === issuer.operationId);
    assert.deepEqual(JSON.parse(t.projection), { id: "guid", displayName: "string" });
    assert.deepEqual(p, { groupMail: true, groupMailSelect: ["groupTypes"], produces: { field: "id", kind: "mail.group" } });
    return;
  }
  const parent = registry.get(authority);
  assert(parent?.scope === scope && parent.authority === authority && parent.operationId === "me.ListMemberOf" &&
    parent.version === "v1.0" && parent.path === "/me/memberOf", "missing membership issuer");
  const joined = route.op === "people.groups.joinedSizes";
  const sourceId = joined ? route.operationId : route.version + ":" + route.operationId;
  assert(t.operationId === route.operationId && source.id === sourceId &&
    t.version === route.version && t.path === route.path && t.target === (joined ? "users" : "groups") && t.scope === route.scope &&
    t.documentation === route.documentation && t.paging === route.paging, "unexpected membership consumer");
  assert.deepEqual(JSON.parse(t.projection), route.fields);
  assert.deepEqual(p, { args: route.args, ids: route.ids, consumes: route.consumes, groupMail: true,
    ...("produces" in route && { produces: route.produces }), ...("skipTop" in route && { skipTop: route.skipTop }),
    ...(t.id === "mail.groups.summary" && { groupMailSelect: ["groupTypes"] }),
    ...(t.id.startsWith("calendar.membership.") && t.id !== "calendar.membership.primary" && { groupMailSelect: ["sensitivity"] }),
    ...("calendarWindow" in route && { calendarWindowDays: 31 }),
    ...(route === planner && { taskContainer: "basicGroup" }),
    ...(joined && { ownPeople: true }), ...("binary" in route && { binary: route.binary }),
    ...("size" in route.args && { photoSizes: photoSize.options }),
    ...("matchArgs" in route && { matchArgs: route.matchArgs }),
    groupMailHelpers: [{ operationId: "me.ListMemberOf", method: "GET", version: "v1.0", path: "/me/memberOf",
      documentation: "user-list-memberof", scope, authority, body: null, select: ["id", "groupTypes"], top: 999,
      consumer: t.operationId }] });
  return [selected];
};
