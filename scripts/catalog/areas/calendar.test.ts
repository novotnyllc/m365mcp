import assert from "node:assert/strict";
import test from "node:test";
import { classify, documentationSource, families, type Source } from "../families.ts";
import { reminderChanges } from "../../../packages/graph/src/changes/calendar.ts";
import { groupCalendarReads } from "../../../packages/graph/src/reads/calendar-group.ts";
import { groupMembership } from "../../../packages/graph/src/reads/mail-groups.ts";
import { selfCalendarReads } from "../../../packages/graph/src/reads/calendar-self.ts";
import { calendarDeltaReads } from "../../../packages/graph/src/reads/calendar-delta.ts";
import { reads, reminderView } from "../../../packages/graph/src/reads/calendar.ts";
import { calendarMemberLookup, sharedCalendarReads, pendingSharedCalendarReads } from "../../../packages/graph/src/reads/calendar-shared.ts";
import { eligibility } from "../eligibility.ts";
import { resolveSources, trustedChanges, trustedReads, verifyPrerequisites } from "../resolution.ts";
import { area, assertAvailabilityEvidence, assertCalendarOperations, assertCalendarOwnerEvidence, assertDeltaEvidence, resolutions } from "./calendar.ts";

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
  assert.equal(lookup("GET /me/reminderView(startDateTime='{}',endDateTime='{}')", "user-reminderview")?.target, "signed-in mailbox");
  assert.equal(lookup("GET /me/reminderView(endDateTime='{}',startDateTime='{}')", "user-reminderview"), undefined);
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
  const aliases = resolutions.filter(row => row.kind === "alias" && row.target === "users");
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
  const reviewed = [...sharedCalendarReads, ...pendingSharedCalendarReads];
  const delegated = trustedReads(reviewed);
  assert.equal(delegated.length, 5);
  verifyPrerequisites(trustedReads([calendarMemberLookup, ...reviewed]));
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
    if (read.id === "calendar.shared.view" || read.id === "calendar.shared.instances") {
      assert.equal(p.calendarWindowDays, 31);
      assert.equal(p.args.startDateTime, "dateTime");
      assert.equal(p.args.endDateTime, "dateTime");
      assert.equal(p.produces, undefined);
      assert.deepEqual(p.sharedSelect, read.id === "calendar.shared.instances" ? ["sensitivity", "seriesMasterId"] : ["sensitivity"]);
    }
    if (read.id === "calendar.shared.event" || read.id === "calendar.shared.instances") {
      assert.deepEqual(p.consumes.eventId.parents, ["userId", "calendarId"]);
      assert.deepEqual(p.consumes.eventId.from, ["calendar.shared.events"]);
    }
  }
});

test("only the two documented member GETs with default-only issuers can share a default calendar transport", () => {
  const aliases = resolutions.filter(row => row.kind === "alias" && row.target === "me");
  assert.equal(aliases.length, 2);
  for (const alias of aliases) {
    assert.ok(alias.kind === "alias");
    assert.match(alias.path, /^\/me\/events\/\{event-id\}\/(instances|attachments)$/);
    const read = reads.find(entry => entry.right.id === alias.transportId)?.transport;
    assert.ok(read && read.path === alias.path.replace("/me/", "/me/calendar/"));
    assert.deepEqual(JSON.parse(alias.preconditions).consumes, {
      eventId: { kind: "calendar.defaultEvent", from: ["calendar.personal.events", "calendar.personal.view"] },
    });
    const source: Source = {
      topic: "Calendar", subgroup: "calendar", version: "v1.0", id: alias.sourceId, kind: "operation",
      operationId: alias.sourceId.slice("v1.0:".length), method: "GET", path: alias.path, scopes: [read.scope],
      documentation: [read.documentation], selector: "me", grouped: [read.path], body: false, unusual: false,
      parameters: ["event-id", "$select", "#/components/parameters/top", ...(alias.path.endsWith("/instances") ? ["startDateTime", "endDateTime"] : [])],
    };
    const anchor = { ...source, id: "v1.0:" + read.operationId, path: read.path, operationId: read.operationId, grouped: [source.path] };
    const selected = resolutions.find(row => row.sourceId === anchor.id);
    assert.ok(selected?.kind === "selected");
    const pages = new Map([["v1.0:api/" + read.documentation + ".md", [read.scope]]]);
    const review = (row: Source) => resolveSources(families([area], [
      row, source, documentationSource("v1.0", "place-list", [], { topic: "Calendar", subgroup: "places", request: "GET /places/{}" }),
    ]), pages, [read], new Map([["Calendar", [selected, alias]]]));
    assert.equal(review(anchor).find(r => r.sourceId === source.id)?.kind, "alias");
    assert.throws(() => review({ ...anchor, grouped: [] }), /invalid navigation alias/);
    assert.throws(() => review({ ...anchor, parameters: ["event-id", "other"] }), /different navigation parameters/);
    const target = lookup("GET " + read.path)?.target;
    assert.equal(classify(area, source)?.target, target);
    for (const changes of [{ scopes: [] }, { grouped: [] }, { parameters: [] }, { documentation: [] }, { version: "beta" }, { selector: "users" },
      { operationId: "me.GetEvents" }, { path: alias.path.replace("/me/", "/me/calendars/{calendar-id}/") }])
      assert.notEqual(classify(area, { ...source, ...changes })?.target, target);
  }
});

test("reminder proofs use only the reviewed, case-sensitive time literals on both pins", () => {
  const path = "/me/reminderView(startDateTime='{}',endDateTime='{}')";
  const proofs = resolutions.filter(p => p.kind !== "excluded" && p.transportId === "calendar.personal.reminders");
  assert.deepEqual(proofs.map(p => [p.kind, p.sourceId, p.kind !== "excluded" && p.path]), [
    ["omission", "v1.0:api/user-reminderview.md#GET " + path, path],
    ["alternate", "beta:api/user-reminderview.md#GET " + path, path],
  ]);
});

test("reminder changes require both independent issuers and the exact signed-in event and reminder checks", () => {
  const primary = reads.find(r => r.right.id === "calendar.personal.default");
  assert.ok(primary);
  const issuers = trustedReads([primary, reminderView]);
  const actions = trustedChanges(reminderChanges, issuers);
  assert.deepEqual(actions.map(a => a.id).sort(), ["calendar.dismissReminder", "calendar.snoozeReminder"]);
  for (const action of actions) {
    verifyPrerequisites([...issuers, action]);
    for (const issuer of issuers) {
      assert.throws(() => verifyPrerequisites([issuer, action]), /missing or incompatible producer/);
    }
    assert.throws(() => verifyPrerequisites([...trustedReads(reads), action]), /missing or incompatible producer/);
    const proofs = resolutions.filter(r => r.kind !== "excluded" && r.transportId === action.id);
    assert.equal(proofs.length, 1);
    const [proof] = proofs;
    assert.ok(proof?.kind === "selected");
    assert.equal(proof.sourceId, "v1.0:me.calendar.events.event." + action.id.slice("calendar.".length));
    assert.equal(proof.method, "POST");
    assert.equal(proof.target, "me");
    assert.equal(proof.scope, "Calendars.ReadWrite");
    assert.equal(proof.effect, "write");
    assert.equal(proof.preconditions, action.preconditions);
    assert.deepEqual(proof.preflights?.map(r => [r.sourceId, r.scope]), [
      ["v1.0:me.GetCalendar", "Calendars.ReadBasic"],
      ["v1.0:me.calendar.GetEvents", "Calendars.Read"],
      [reminderView.transport.operationId, "Calendars.ReadBasic"],
    ]);
  }
});

test("the group event reminder restriction never discharges user calendar routes", () => {
  for (const version of ["v1.0", "beta"]) {
    for (const action of ["dismissReminder", "snoozeReminder"]) {
      const routes = [
        ["groups.group", "/groups/{group-id}"],
        ["groups.group.calendar", "/groups/{group-id}/calendar"],
        ["me", "/me"],
        ["me.calendar", "/me/calendar"],
        ["me.calendars.calendar", "/me/calendars/{calendar-id}"],
        ["me.calendarGroups.calendarGroup.calendars.calendar", "/me/calendarGroups/{calendarGroup-id}/calendars/{calendar-id}"],
        ["users.user", "/users/{user-id}"],
        ["users.user.calendar", "/users/{user-id}/calendar"],
        ["users.user.calendars.calendar", "/users/{user-id}/calendars/{calendar-id}"],
        ["users.user.calendarGroups.calendarGroup.calendars.calendar", "/users/{user-id}/calendarGroups/{calendarGroup-id}/calendars/{calendar-id}"],
      ] as const;
      const sources: Source[] = routes.map(([entity, prefix]) => {
        const path = prefix + "/events/{event-id}/" + action;
        const operationId = entity + ".events.event." + action;
        return { kind: "operation", topic: "Calendar", subgroup: "calendar", version, method: "POST", path,
          id: version + ":" + operationId, operationId, selector: prefix.split("/")[1]!, body: action === "snoozeReminder",
          parameters: Array.from(path.matchAll(/\{([\w-]+)\}/g), match => match[1]!), scopes: [], documentation: [], grouped: [], unusual: false };
      });
      const decisions = eligibility({ sources, pageScopes: new Map() });
      assert.equal(decisions.length, sources.length);
      for (const decision of decisions) {
        if (decision.sourceId.startsWith(version + ":groups.")) {
          assert.equal(decision.kind, "excluded");
          assert.equal(decision.evidence, version + ":resources/event.md");
        } else assert.equal(decision.kind, "pending");
      }
    }
  }
});

test("delta proof requires the exact API request and scope on each version, with no cross-owner alias", () => {
  const selected = trustedReads(calendarDeltaReads);
  verifyPrerequisites([...trustedReads(reads), ...selected]);
  assert.throws(() => verifyPrerequisites(selected), /incompatible producer/);
  const requests = new Map<string, Set<string>>();
  for (const version of ["v1.0", "beta"]) {
    for (const owner of ["/me", "/users/{}"]) {
      for (const [slug, suffix] of [["calendar-delta", "/calendars/delta"], ["event-delta", "/calendarView/delta"],
        ...(version === "beta" ? ["/events/delta", "/calendar/events/delta", "/calendars/{}/events/delta",
          "/calendarGroups/{}/calendars/{}/events/delta", "/calendars/{}/calendarView/delta"].map(s => ["event-delta", s]) : [])]) {
        const page = version + ":api/" + slug + ".md";
        const routes = requests.get(page) ?? new Set<string>();
        routes.add("GET " + owner + suffix);
        requests.set(page, routes);
      }
    }
  }
  const pageScopes = new Map([...requests.keys()].map(key => [key, ["Calendars.ReadBasic"]]));
  const evidence = { apiRequests: requests, pageScopes, sources: [] };
  assertDeltaEvidence(evidence);
  const delta = resolutions.filter(r => r.kind !== "excluded" && selected.some(s => s.id === r.transportId));
  assert.equal(delta.filter(d => d.kind === "omission").length, 14);
  assert.equal(delta.filter(d => d.kind === "alternate").length, 4);
  for (const [page, routes] of requests) {
    assert.throws(() => assertDeltaEvidence({ ...evidence, unsupported: new Set([page]) }));
    assert.throws(() => assertDeltaEvidence({ ...evidence, pageScopes: new Map(pageScopes).set(page, ["Calendars.Read.Shared"]) }));
    for (const request of routes) {
      const proof = delta.find(r => r.sourceId === page + "#" + request);
      assert.ok(proof && (proof.kind === "omission" || proof.kind === "alternate"));
      const t = selected.find(r => r.id === proof.transportId);
      assert.ok(t);
      assert.equal(proof.authority, t.authority);
      assert.equal(proof.projection, t.projection);
      assert.equal(proof.preconditions, t.preconditions);
      assert.equal(proof.scope, "Calendars.ReadBasic");
      assert.equal(proof.paging, "page");
      assert.equal(proof.target, request.startsWith("GET /users/") ? "users" : "me");
      assert.equal(JSON.parse(t.preconditions).ownCalendar, proof.target === "users" ? true : undefined);
      const changed = new Set(routes);
      changed.delete(request);
      changed.add(request + "()");
      assert.throws(() => assertDeltaEvidence({ ...evidence, apiRequests: new Map(requests).set(page, changed) }));
    }
  }
});

test("signed-in and group Calendar version matches require the same request, delegated scope, parameters and protected ancestry", () => {
  const reads = trustedReads([...selfCalendarReads, ...groupCalendarReads, groupMembership]);
  verifyPrerequisites(reads);
  assert.throws(() => verifyPrerequisites(reads.filter(r => r.id !== groupMembership.right.id)), /incompatible producer/);
  assert.throws(() => verifyPrerequisites(reads.filter(r => r.id !== "calendar.self.groups")), /incompatible producer/);
  const sources: Source[] = [];
  const pageScopes = new Map<string, string[]>();
  const apiRequests = new Map<string, Set<string>>();
  for (const proof of resolutions) {
    if (proof.kind === "excluded" || !reads.some(read => read.id === proof.transportId)) continue;
    assert(proof.kind === "selected" || proof.kind === "alternate" || proof.kind === "omission");
    const page = proof.version + ":api/" + proof.documentation + ".md";
    const request = "GET " + proof.path.replace(/\{[\w-]+\}/g, "{}");
    const requests = apiRequests.get(page) ?? new Set<string>();
    requests.add(request);
    apiRequests.set(page, requests);
    pageScopes.set(["calendar-get", "user-reminderview", "calendar-list-calendarpermissions", "calendarpermission-get"].includes(proof.documentation) || proof.sourceId === "v1.0:me.ListCalendarView" ? page + "#" + proof.sourceId : page, [proof.scope]);
    const preconditions = JSON.parse(proof.preconditions);
    assert.equal(preconditions.ownCalendar, proof.target === "users" ? true : undefined);
    assert.equal(preconditions.args?.userId, undefined);
    if (proof.sourceId.startsWith(page + "#")) {
      sources.push(documentationSource(proof.version, proof.documentation, [proof.scope], { topic: "Calendar", subgroup: "calendar", request }));
      continue;
    }
    const parameters = [...proof.path.matchAll(/\{([\w-]+)\}/g)].map(match => String(match[1]));
    if (preconditions.calendarWindowDays) parameters.push("startDateTime", "endDateTime");
    if (proof.paging === "page") parameters.push(...["top", "skip", "search", "filter", "count"].map(k => "#/components/parameters/" + k), "$orderby");
    parameters.push("$select", "$expand");
    sources.push({ kind: "operation", topic: "Calendar", subgroup: "calendar", grouped: [], unusual: false, body: false, parameters,
      selector: proof.target, id: proof.sourceId, operationId: proof.sourceId.split(":").slice(1).join(":"), version: proof.version,
      documentation: [proof.documentation], method: "GET", path: proof.path, scopes: [proof.scope] });
  }
  assert.equal(sources.length, 77);
  const input = { sources, pageScopes, apiRequests };
  assertCalendarOperations(input);
  assert.throws(() => assertCalendarOperations({ ...input, pageScopes: new Map(pageScopes)
    .set("beta:api/group-list-calendarview.md", ["Calendars.ReadBasic"]) }));
  const unbound = new Map(pageScopes);
  unbound.delete("beta:api/calendar-get.md#beta:groups.GetCalendar");
  unbound.set("beta:api/calendar-get.md", ["Group.Read.All"]);
  assert.throws(() => assertCalendarOperations({ ...input, pageScopes: unbound }));
  const row = sources.find(r => r.id === "beta:users.calendarGroups.calendars.events.ListInstances");
  assert(row?.kind === "operation");
  const page = "beta:api/event-list-instances.md";
  for (const patch of [{ scope: "Calendars.Read.Shared", scopes: ["Calendars.Read.Shared"] }, { selector: "me" }, { body: true },
    { path: "/users/{user-id}/events/{event-id}/instances" }, { parameters: row.parameters.filter(key => key !== "startDateTime") }]) {
    assert.throws(() => assertCalendarOperations({ ...input, sources: sources.map(s => s === row ? { ...row, ...patch } : s) }));
  }
  assert.throws(() => assertCalendarOperations({ ...input, unsupported: new Set([page]) }));
  assert.throws(() => assertCalendarOperations({ ...input, apiRequests: new Map(apiRequests).set(page, new Set(["GET /me/events/{}/instances"])) }));
  assert.throws(() => assertCalendarOperations({ ...input, pageScopes: new Map(pageScopes).set(page + "#" + row.id, ["Calendars.Read.Shared"]) }));
});

test("availability POST proofs keep exact paths, versioned bodies and operation-specific scopes", () => {
  const sources: Source[] = [];
  const pageScopes = new Map<string, string[]>();
  const apiRequests = new Map<string, Set<string>>();
  const groupSchemas = new Map<string, string>();
  for (const version of ["v1.0", "beta"]) {
    for (const [operationId, path, slug, scope] of [
      ["me.findMeetingTimes", "/me/findMeetingTimes", "user-findmeetingtimes", "Calendars.Read.Shared"],
      ["users.user.findMeetingTimes", "/users/{user-id}/findMeetingTimes", "user-findmeetingtimes", "Calendars.Read.Shared"],
      ["users.user.calendar.getSchedule", "/users/{user-id}/calendar/getSchedule", "calendar-getschedule", "Calendars.ReadBasic"],
    ] as const) {
      const page = version + ":api/" + slug + ".md";
      const id = version + ":" + operationId;
      const requests = apiRequests.get(page) ?? new Set<string>();
      requests.add("POST " + path.replace("{user-id}", "{}"));
      apiRequests.set(page, requests);
      pageScopes.set(page, [scope]);
      groupSchemas.set(id, slug);
      const self = path.startsWith("/users/");
      const selector = self ? "users" : "me";
      sources.push({ kind: "operation", topic: "Calendar", subgroup: "calendar", id, operationId, path, version, selector,
        method: "POST", documentation: [slug], scopes: [scope], grouped: [], unusual: false, body: true, parameters: self ? ["user-id"] : [] });
      const proof = resolutions.find(r => r.sourceId === id);
      assert(proof && proof.kind === (version === "beta" ? "alternate" : "selected"));
      assert.equal(proof.scope, scope);
      assert.equal(proof.effect, "read");
      const controls = JSON.parse(proof.preconditions);
      assert.equal(controls.ownAvailability, self || undefined);
      if (slug === "calendar-getschedule") assert.equal(controls.schedule.availabilityViewInterval, 30);
      else {
        assert.equal(controls.meetingTimes.requireFree, true);
        assert.equal(controls.meetingTimes.minimumAttendeePercentage, 100);
      }
    }
  }
  const input = { sources, pageScopes, apiRequests, groupSchemas };
  assertAvailabilityEvidence(input);
  for (const row of sources) {
    const page = row.version + ":api/" + row.documentation[0] + ".md";
    assert.throws(() => assertAvailabilityEvidence({ ...input, sources: sources.map(s => s === row ? { ...s, body: false } : s) }));
    assert.throws(() => assertAvailabilityEvidence({ ...input, groupSchemas: new Map(groupSchemas).set(row.id, "changed") }));
    assert.throws(() => assertAvailabilityEvidence({ ...input, pageScopes: new Map(pageScopes).set(page, ["Calendars.ReadWrite"]) }));
    assert.throws(() => assertAvailabilityEvidence({ ...input, apiRequests: new Map(apiRequests).set(page, new Set(["GET /me"])) }));
  }
});

test("both Calendar versions require unique keys and documented boolean owner checks", () => {
  const resourcePages = new Map<string, string>();
  const evidence = { sources: [], pageScopes: new Map(), resourcePages };
  const calendar = [
    "|id|String|The calendar's unique identifier.|",
    "|canShare|Boolean|Only the user who created the calendar can share it.|",
    "|isSharedWithMe|Boolean|This property is always `false` for a calendar owner.|",
    "|isDefaultCalendar|Boolean|`true` if this is the default calendar where new events are created by default, `false` otherwise.|",
  ];
  for (const version of ["v1.0", "beta"]) {
    resourcePages.set(version + ":resources/calendargroup.md", "|id|String|The group's unique identifier.|");
    resourcePages.set(version + ":resources/calendar.md", calendar.join("\n"));
  }
  assertCalendarOwnerEvidence(evidence);
  for (const [page, text] of resourcePages) {
    for (const change of [text.replace("unique", "temporary"), ...(page.endsWith("/calendar.md")
      ? [text.replace("Only the user", "Anyone"), text.replace("always", "sometimes"),
        text.replace("isDefaultCalendar|Boolean", "isDefaultCalendar|String")] : [])]) {
      resourcePages.set(page, change);
      assert.throws(() => assertCalendarOwnerEvidence(evidence), /ownership evidence/);
    }
    resourcePages.set(page, text);
  }
});
