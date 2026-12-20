import assert from "node:assert/strict";
import { availabilityReads } from "../../packages/graph/src/reads/calendar-availability.ts";
import { calendarMemberLookup, pendingSharedCalendarReads, sharedCalendarReads } from "../../packages/graph/src/reads/calendar-shared.ts";
import { facetReads, profileSummaries } from "../../packages/graph/src/reads/people-facets.ts";
import { photoReads } from "../../packages/graph/src/reads/people-photo.ts";
import { memberLookup, sharedPeopleReads } from "../../packages/graph/src/reads/people-shared.ts";
import { directory, type sharedMailEvidence } from "./resolution-shared-mail.ts";

const issuers = { people: memberLookup.transport, calendar: calendarMemberLookup.transport };
const reviewed = new Map([memberLookup, calendarMemberLookup, ...sharedCalendarReads, ...pendingSharedCalendarReads, ...sharedPeopleReads, ...facetReads, ...profileSummaries.filter(r => r.operation.topic === "people.colleague"),
  ...photoReads.filter(read => read.operation.topic === "people.colleague")]
  .map(({ transport }) => [transport.id, transport]));

// Descriptor equality includes all protected inputs, outputs, projections, and
// paging. Prove the auxiliary wire requests against their own sources as well.
export const peerEvidence: typeof sharedMailEvidence = (t, source, registry, lookup, pages) => {
  const p = JSON.parse(t.preconditions);
  // findMeetingTimes requires Calendars.Read.Shared even when the path is
  // fixed to the caller. These exact query contracts never accept a peer ID.
  const availability = availabilityReads.find(read => read.transport.id === t.id);
  if (availability) {
    assert.deepEqual(t, availability.transport, "availability descriptor mismatch");
    assert(source.id === t.version + ":" + t.operationId && t.method === "POST" && t.effect === "read" &&
      p.ownAvailability === (t.target === "users" ? true : undefined) && !p.args.userId &&
      !p.consumes && !p.produces && !p.sharedMember && !p.sharedResource);
    return;
  }
  const expected = reviewed.get(t.id);
  if (!expected) {
    assert(!(t.scope === "Calendars.Read.Shared" && t.target === "users") && !p.sharedMember && !p.sharedResource && !p.sharedHelpers &&
      !source.id.startsWith("v1.0:concepts/outlook-get-shared-contacts-folders.md#"), "unexpected delegated request");
    return;
  }
  assert.deepEqual(t, expected, "delegated descriptor mismatch");
  const workload = p.sharedMember ?? p.sharedResource;
  assert((workload === "calendar" || workload === "people") && t.method === "GET" && t.target === "users" &&
    t.effect === "read" && t.authority === t.id);
  const calendar = workload === "calendar";
  const issuer = calendar ? issuers.calendar : issuers.people;
  if (p.sharedMember) {
    assert(source.id === directory && t.id === issuer.id && t.scope === "User.Read.All" &&
      !p.sharedResource && !p.sharedHelpers && t.paging === "page");
    assert.deepEqual(p.filter, { field: "mail", op: "eq", arg: "email" });
    assert.deepEqual(p.args, { email: "smtp" });
    assert.deepEqual(p.produces, { field: "id", kind: calendar ? "calendar.sharedPeer" : "people.member" });
    return;
  }
  assert.deepEqual(registry.get(issuer.id), issuer, "missing delegated issuer");
  assert.deepEqual(p.consumes.userId, { kind: calendar ? "calendar.sharedPeer" : "people.member", from: [issuer.id] });
  if (facetReads.some(entry => entry.operation.op === t.id)) {
    assert(t.version === "beta" && t.scope === "User.Read.All" && t.path.startsWith("/users/{user-id}/profile/"));
    assert.deepEqual(p.sharedSelect, ["allowedAudiences"]);
    if (t.paging === "single") {
      const selector = t.id.replace(/\.detail$/, ".select");
      const list = registry.get(selector);
      assert(list && list.paging === "page" && t.path.startsWith(list.path + "/{") && list.scope === t.scope &&
        list.authority === selector && list.id === selector, "missing protected colleague selector");
      assert.deepEqual(list, reviewed.get(selector));
      assert.deepEqual(p.consumes.entryId, { kind: selector, from: [selector], parents: ["userId"] });
    } else assert.deepEqual(p.produces, { kind: t.id, field: "id" });
  }
  if (t.id === "calendar.shared.view" || t.id === "calendar.shared.instances") {
    const instances = t.id === "calendar.shared.instances";
    assert(t.version === "v1.0" && t.scope === "Calendars.Read.Shared" && t.paging === "page" &&
      p.calendarWindowDays === 31 && !p.produces && !Object.hasOwn(JSON.parse(t.projection), "id"));
    assert.deepEqual(p.sharedSelect, instances ? ["sensitivity", "seriesMasterId"] : ["sensitivity"]);
    assert.deepEqual(p.consumes.calendarId, { kind: "calendar.sharedPrimary", from: ["calendar.shared.primary"], parents: ["userId"] });
    if (instances) {
      assert.deepEqual(registry.get("calendar.shared.events"), reviewed.get("calendar.shared.events"), "missing shared series issuer");
      assert.deepEqual(p.consumes.eventId, { kind: "calendar.sharedEvent", from: ["calendar.shared.events"], parents: ["userId", "calendarId"] });
    }
  }
  const member = "v1.0:users.user.GetUser";
  const check = lookup(member);
  assert(check?.group.status === "review" && check.group.effect === "read" && check.source.kind === "operation" &&
    check.source.id === member && check.source.method === "GET" && check.source.path === "/users/{user-id}" &&
    check.source.documentation.includes("user-get") && check.source.scopes.includes("User.Read.All") &&
    pages.get("v1.0:api/user-get.md")?.includes("User.Read.All"), "missing current member check");
  const common = { method: "GET", version: "v1.0", consumer: t.operationId, body: null };
  const helpers: unknown[] = [{ ...common, operationId: "users.user.GetUser", path: "/users/{user-id}",
    documentation: "user-get", scope: "User.Read.All", authority: issuer.id,
    select: ["id", "mail", "userType", "externalUserState", "creationType", "accountEnabled"] }];
  const ids = [member];
  const parentId = calendar ? "calendar.shared.primary" : "people.shared.folder";
  if (t.id !== parentId && (calendar || t.id.startsWith("people.shared."))) {
    const parent = registry.get(parentId);
    assert(parent && parent.scope === (calendar ? "Calendars.Read.Shared" : "Contacts.Read.Shared"));
    assert.deepEqual(parent, reviewed.get(parentId));
    const id = calendar ? "v1.0:users.GetCalendar" : parent.operationId;
    const proof = lookup(id);
    assert(proof?.group.status === "review" && proof.group.effect === "read" &&
      proof.source.id === id && proof.source.method === "GET" && proof.source.scopes.includes(parent.scope) &&
      pages.get(calendar ? "v1.0:api/calendar-get.md#" + id : id)?.includes(parent.scope), "missing delegated parent");
    helpers.push({ ...common, operationId: parent.operationId, path: parent.path, documentation: parent.documentation,
      scope: parent.scope, authority: parentId, select: calendar
        ? ["id", "canViewPrivateItems", "owner", "canShare", "isDefaultCalendar", "isSharedWithMe"] : ["id"] });
    ids.push(id);
  }
  assert.deepEqual(p.sharedHelpers, helpers);
  return ids;
};
