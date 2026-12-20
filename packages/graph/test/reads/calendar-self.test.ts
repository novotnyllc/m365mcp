import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { groupCalendarSpecs } from "../../src/calendar-group.ts";
import { groupCalendarReads } from "../../src/reads/calendar-group.ts";
import { groupMembership } from "../../src/reads/mail-groups.ts";
import { selfCalendarSpecs } from "../../src/calendar-self.ts";
import { defineRead } from "../../src/contracts.ts";
import { selfCalendarReads } from "../../src/reads/calendar-self.ts";
import { evidenceReads, extraReads } from "../../src/registry.ts";
import { MailReader, type GraphGrant } from "../../src/transport.ts";

const identity = { oid: "11111111-1111-4111-8111-111111111111", tid: "22222222-2222-4222-8222-222222222222" };
const range = { startDateTime: "2030-01-07T00:00:00Z", endDateTime: "2030-01-08T00:00:00Z" };
const calendar = { id: "Calendar=", name: "Team", color: "blue", canShare: true, isSharedWithMe: false, isDefaultCalendar: false };
const master = { id: "Event=", type: "seriesMaster", isAllDay: false, isCancelled: false, subject: "Review",
  start: { dateTime: "2030-01-07T10:00:00", timeZone: "UTC" }, end: { dateTime: "2030-01-07T11:00:00", timeZone: "UTC" },
  isOrganizer: false, showAs: "busy", responseStatus: { response: "accepted" }, isReminderOn: true, reminderMinutesBeforeStart: 5,
  recurrence: null, body: { content: "PRIVATE" }, attendees: ["PRIVATE"] };
const instance = { ...master, id: "Exception=", seriesMasterId: master.id, type: "exception", originalStart: range.startDateTime };

test("all signed-in calendar routes have a closed authority and selector", () => {
  assert.equal(selfCalendarReads.length, 38);
  for (const spec of selfCalendarSpecs()) {
    const read = selfCalendarReads.find(r => r.transport.id === spec.op);
    assert.ok(read && evidenceReads.includes(read));
    assert.ok(extraReads.includes(read));
    const { example, label, terms } = read.operation;
    const values: Record<string, string> = { ...range, permissionId: "Role=", calendarGroupId: "Group=", calendarId: calendar.id, eventId: master.id };
    const args = Object.fromEntries(Object.keys(example).map(name => [name, values[name]]));
    const { url } = read.plan(args, identity);
    assert.equal(url.origin, "https://graph.microsoft.com");
    const self = spec.target === "users";
    assert.equal(url.pathname, "/" + spec.version + spec.path.replace("{user-id}", identity.oid)
      .replace("{StartDateTime}", "2030-01-07T00:00:00.0000000").replace("{EndDateTime}", "2030-01-08T00:00:00.0000000")
      .replace("{calendarPermission-id}", "Role%3D").replace("{calendarGroup-id}", "Group%3D").replace("{calendar-id}", "Calendar%3D").replace("{event-id}", "Event%3D"));
    const reminder = spec.documentation === "user-reminderview";
    assert.equal(url.searchParams.has("$top"), spec.paging === "page" && !reminder);
    assert.equal(url.searchParams.has("startDateTime"), "calendarWindow" in spec && !reminder);
    assert.doesNotMatch(String(url.searchParams.get("$select")), /body|attendees|contentBytes|webLink/);
    assert.equal(read.right.scopes[0], spec.op.endsWith(".attachments") ? "Calendars.Read" : "Calendars.ReadBasic");
    assert.throws(() => read.plan({ ...args, userId: identity.oid }, identity));
    if (self) assert.throws(() => read.plan(args));
    for (const change of [{ ownCalendar: !self }, { path: "/users/{user-id}/calendar/events" + "/extra" },
      { scope: "Calendars.Read.Shared" }, { fields: { subject: "string", body: "string" } }, { skipSelect: !reminder }, { sharedResource: "calendar" }]) {
      assert.throws(() => defineRead(Object.assign({ ...spec, label, terms, example: args, description: "Test" }, change)));
    }
    if ("calendarWindow" in spec) assert.throws(() => read.plan({ ...args, endDateTime: "2030-02-08T00:00:00Z" }, identity));
  }
});

function setup(t: TestContext, contracts = selfCalendarReads) {
  const rights: string[] = [];
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const store = new Map<string, string>();
  const reader = new MailReader(() => ({
    async get(_, key) { return store.get(key); },
    async put(_, value, _expires, check) {
      check();
      const token = crypto.randomUUID();
      store.set(token, value);
      return token;
    },
  }), { exec(query, ...args) { return db.prepare(query).all(...args); } }, contracts);
  const grant: GraphGrant = { identity, clientId: "client", lineage: "line", generation: 1, revision: 1, rev: "rev", policyVersion: "one",
    rights: contracts.map(c => c.right), recheck() {}, dispatch(op, prepare) { rights.push(op); return prepare("synthetic")(); } };
  const calls: URL[] = [];
  const replies: unknown[] = [];
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    calls.push(new URL(request.url));
    assert.equal(request.method, "GET");
    assert.ok(replies.length);
    const row = replies.shift();
    return row instanceof Response ? row : Response.json(row);
  });
  return { reader, grant, calls, replies, rights };
}

test("a protected series, calendar and group stay bound across detail, exceptions and attachment metadata", async t => {
  const { reader, grant, calls, replies } = setup(t);
  const run = (op: string, args: Record<string, unknown>) => reader.read(grant, "calendar.self." + op, args);
  replies.push({ value: [{ id: "Group=", name: "A" }, { id: "Other=", name: "B" }] });
  const groups = await run("groups", {});
  const group = { calendarGroupId: groups.items[0]?.id };
  replies.push({ value: [calendar, { ...calendar, id: "Also=", name: "Also" },
    { ...calendar, isSharedWithMe: true, canShare: false }, { ...calendar, isDefaultCalendar: true }] });
  const calendars = await run("groupCalendars", group);
  assert.equal(calendars.items.length, 2);
  const parent = { ...group, calendarId: calendars.items[0]?.id };
  replies.push({ value: [master] });
  const events = await run("grouped.events", parent);
  const args = { ...parent, eventId: events.items[0]?.id };
  const count = calls.length;
  await assert.rejects(run("grouped.event", { ...args, calendarGroupId: groups.items[1]?.id }));
  await assert.rejects(run("grouped.event", { ...args, calendarId: calendars.items[1]?.id }));
  await assert.rejects(run("mailbox.event", { eventId: args.eventId }));
  await assert.rejects(run("grouped.event", { ...args, eventId: master.id }));
  assert.equal(calls.length, count);
  replies.push(master);
  const detail = await run("grouped.event", args);
  assert.equal(detail.items[0]?.id, args.eventId);
  assert.deepEqual(detail.items[0]?.responseStatus, { response: "accepted" });
  replies.push({ ...master, id: "Other=" });
  await assert.rejects(run("grouped.event", args));
  replies.push({ value: [instance, { ...instance, id: "Occurrence=", type: "occurrence" }] });
  const instances = await run("grouped.instances", { ...args, ...range });
  assert.deepEqual(instances.items.map(item => item.type), ["exception", "occurrence"]);
  assert.match(String(calls.at(-1)?.searchParams.get("$select")), /seriesMasterId/);
  for (const change of [{ id: master.id }, { type: "singleInstance" }, { seriesMasterId: "Other=" }, { seriesMasterId: null }]) {
    replies.push({ value: [{ ...instance, ...change }] });
    await assert.rejects(run("grouped.instances", { ...args, ...range }));
  }
  const file = { name: "agenda.txt", size: 30, contentType: "text/plain", isInline: false };
  replies.push({ value: [{ ...file, contentBytes: "PRIVATE" }] });
  const files = await run("grouped.attachments", args);
  assert.deepEqual(files.items, [file]);
  assert.doesNotMatch(JSON.stringify([groups, calendars, events, detail, instances, files]), /PRIVATE|Event=|Calendar=|Group=|Exception=|Other=|seriesMasterId/);
});

test("direct Microsoft 365 membership proves only the group selector, with fresh checks on both sides of each read", async t => {
  const { reader, grant, calls, replies, rights } = setup(t, [groupMembership, ...groupCalendarReads]);
  const membership = groupMembership.right.id;
  const first = { "@odata.type": "#microsoft.graph.group", id: "33333333-3333-4333-8333-333333333333", displayName: "Team", groupTypes: ["Unified"] };
  const second = { ...first, id: "44444444-4444-4444-8444-444444444444" };
  const pass = { value: [first, second] };
  replies.push(pass);
  const groups = await reader.read(grant, membership, {});
  const selected = { groupId: groups.items[0]?.id };
  const run = (op: string, args: Record<string, unknown>) => reader.read(grant, "calendar.membership." + op, args);
  const event = { ...master, sensitivity: "normal" };
  const other = ["personal", "private", "confidential"].map(sensitivity => ({ ...event, sensitivity, subject: "PRIVATE" }));
  const success = async (op: string, args: Record<string, unknown>, data: object, suffix: string) => {
    replies.push(pass, data, pass);
    const result = await run(op, args);
    assert.deepEqual(rights.slice(-3), [membership, "calendar.membership." + op, membership]);
    assert.deepEqual(calls.slice(-3).map(c => c.pathname),
      ["/v1.0/me/memberOf", "/v1.0/groups/" + first.id + suffix, "/v1.0/me/memberOf"]);
    assert.doesNotMatch(JSON.stringify(result), /PRIVATE|33333333|44444444|Event=|Exception=|groupTypes|sensitivity/);
    assert.equal(result.items.length, 1);
    return result.items[0]!;
  };
  assert.deepEqual(await success("primary", selected, calendar, "/calendar"), { name: "Team", color: "blue" });
  const view = await success("view", { ...selected, ...range }, { value: [{ ...instance, sensitivity: "normal" }, ...other] }, "/calendarView");
  assert.equal(view.type, "exception");
  assert.equal(view.id, undefined);
  for (const [list, item, prefix] of [["events", "event", ""], ["defaultEvents", "defaultEvent", "/calendar"]] as const) {
    const summary = await success(list, selected, { value: [event, ...other] }, prefix + "/events");
    const args = { ...selected, eventId: summary.id };
    const detail = await success(item, args, event, prefix + "/events/Event%3D");
    assert.equal(detail.id, summary.id);
    const count = calls.length;
    await assert.rejects(run(item, { ...args, groupId: groups.items[1]?.id }));
    await assert.rejects(run(prefix ? "event" : "defaultEvent", args));
    await assert.rejects(run(list, { groupId: first.id }));
    const op = "calendar.membership." + list;
    for (const omitted of [op, membership]) {
      await assert.rejects(reader.read({ ...grant, rights: grant.rights.filter(r => r.id !== omitted) }, op, selected));
    }
    assert.equal(calls.length, count);
    replies.push(pass, { ...event, sensitivity: "private" }, pass);
    await assert.rejects(run(item, args));
    replies.push(pass, { value: [master] }, pass);
    await assert.rejects(run(list, selected));
  }
  replies.push(pass, { value: [event] }, { value: [second] });
  await assert.rejects(run("events", selected));
  replies.push({ value: [{ ...first, groupTypes: [] }] });
  const count = calls.length;
  await assert.rejects(run("events", selected));
  assert.equal(calls.length, count + 1);
  assert.equal(replies.length, 0);
});

test("group calendar reads cannot inherit another resource grant or lose their membership guard", () => {
  assert.equal(groupCalendarReads.length, 6);
  for (const spec of groupCalendarSpecs()) {
    const read = groupCalendarReads.find(r => r.right.id === spec.op);
    assert.ok(read && evidenceReads.includes(read) && !extraReads.includes(read));
    assert.deepEqual(read.right.scopes, ["Group.Read.All"]);
    const { label, terms, example } = read.operation;
    for (const change of [{ scope: "GroupMember.Read.All" }, { scope: "Calendars.ReadBasic" }, { groupMail: false },
      { consumes: {} }, { path: "/groups/{group-id}/conversations" }, { fields: { body: "string" } }, { calendarWindow: false }]) {
      assert.throws(() => defineRead(Object.assign({ ...spec, label, terms, example, topic: "calendar.membership",
        source: "Calendar", description: "Test" }, change)));
    }
  }
});

test("metadata reminder views preserve exact named parameters and expose no identifiers or action references", async t => {
  const { reader, grant, replies, calls } = setup(t);
  const fields = { eventSubject: "Review", eventStartTime: master.start, eventEndTime: master.end, reminderFireTime: null };
  for (const [op, target] of [["calendar.mailbox.reminders", "me"], ["calendar.self.reminders", "users/" + identity.oid]] as const) {
    replies.push({ value: [{ ...fields, eventId: "Event=", eventLocation: "PRIVATE", eventWebLink: "PRIVATE", changeKey: "PRIVATE" }] });
    const result = await reader.read(grant, op, range);
    assert.equal(calls.at(-1)?.href, "https://graph.microsoft.com/v1.0/" + target +
      "/reminderView(StartDateTime='2030-01-07T00:00:00.0000000',EndDateTime='2030-01-08T00:00:00.0000000')");
    assert.deepEqual(result.items, [fields]);
    const count = calls.length;
    for (const patch of [{ endDateTime: "2030-01-08T00:00:00+01:00" }, { startDateTime: range.endDateTime },
      { userId: identity.oid }, { limit: 100 }, { endDateTime: "2030-01-08T00:00:00Z')" }]) {
      await assert.rejects(reader.read(grant, op, { ...range, ...patch }));
    }
    assert.equal(calls.length, count);
  }
});

test("only a listed sharing entry on the signed-in primary calendar can be inspected", async t => {
  const { grant, reader, replies, calls } = setup(t);
  const entry = { id: "RGVmYXVsdA==", emailAddress: { name: "My Organization", address: "PRIVATE" }, role: "freeBusyRead",
    isInsideOrganization: true, isRemovable: false, allowedRoles: ["none", "freeBusyRead", "limitedRead", "read", "write"] };
  const access = { ...entry, id: "Member=", role: "delegateWithPrivateEventAccess", emailAddress: { name: "Alex", address: "PRIVATE" } };
  replies.push({ value: [entry, access] });
  const page = await reader.read(grant, "calendar.self.permissions", {});
  assert.equal(calls[0]?.pathname, "/v1.0/users/" + identity.oid + "/calendar/calendarPermissions");
  assert.equal(calls[0]?.searchParams.get("$select"), "id,emailAddress,role,isInsideOrganization");
  assert.deepEqual(page.items.map(r => r.role), ["freeBusyRead", "delegateWithPrivateEventAccess"]);
  assert.doesNotMatch(JSON.stringify(page), /Member=|RGVmYXVsdA|PRIVATE|allowedRoles|isRemovable/);
  const args = { permissionId: page.items[0]?.id };
  const inspect = (value: object) => reader.read(grant, "calendar.self.permission", value);
  await assert.rejects(inspect({ permissionId: entry.id }));
  await assert.rejects(inspect({ ...args, userId: identity.oid }));
  await assert.rejects(inspect({ ...args, role: "write" }));
  await assert.rejects(reader.read(grant, "calendar.self.calendar", { calendarId: args.permissionId }));
  assert.equal(calls.length, 1);
  replies.push(entry);
  const detail = await inspect(args);
  assert.equal(calls.at(-1)?.pathname, calls[0]?.pathname + "/RGVmYXVsdA%3D%3D");
  assert.deepEqual(detail.items, [{ ...entry, emailAddress: { name: "My Organization" }, id: args.permissionId }]);
  replies.push(access);
  await assert.rejects(inspect(args));
});

test("an event calendar role stays bound to the exact mailbox event and cannot select primary-calendar roles", async t => {
  const { grant, reader, replies, calls } = setup(t);
  const entry = { id: "Role=", emailAddress: { name: "Jordan", address: "PRIVATE" }, role: "write",
    isInsideOrganization: true, isRemovable: true, allowedRoles: ["read", "write"] };
  const run = (op: string, args: Record<string, unknown>) => reader.read(grant, "calendar.self." + op, args);
  replies.push({ value: [master, { ...master, id: "Other=" }] });
  const events = await run("mailbox.events", {});
  const eventId = events.items[0]?.id;
  replies.push({ value: [entry] });
  const list = await run("eventPermissions", { eventId });
  const base = "/v1.0/users/" + identity.oid + "/events/Event%3D/calendar/calendarPermissions";
  assert.equal(calls.at(-1)?.pathname, base);
  const permissionId = list.items[0]?.id;
  await assert.rejects(run("eventPermission", { permissionId, eventId: events.items[1]?.id }));
  await assert.rejects(run("permission", { permissionId }));
  await assert.rejects(run("eventPermissions", { eventId: master.id }));
  assert.equal(calls.length, 2);
  replies.push(entry);
  const item = await run("eventPermission", { eventId, permissionId });
  assert.equal(calls.at(-1)?.pathname, base + "/Role%3D");
  assert.deepEqual(item.items[0], { ...entry, id: permissionId, emailAddress: { name: "Jordan" } });
  assert.doesNotMatch(JSON.stringify(item), /PRIVATE|Role=|Event=/);
});

test("only Graph can establish permission visibility for the signed-in calendar owner", async t => {
  const { reader, grant, replies, calls } = setup(t);
  // The event organizer may be different from the owner of the calendar.
  // A mailbox reference cannot establish ownership or override a denial.
  replies.push({ value: [{ ...master, isOrganizer: true }] });
  const events = await reader.read(grant, "calendar.self.mailbox.events", {});
  const eventId = events.items[0]?.id;
  const selected = { eventId };
  for (const [op, args, path] of [
    ["calendar.self.permissions", {}, "/calendar/calendarPermissions"],
    ["calendar.self.eventPermissions", selected, "/events/Event%3D/calendar/calendarPermissions"],
  ] as const) {
    const count = calls.length;
    for (const extra of [{ userId: identity.oid }, { calendarId: calendar.id }, { owner: true }]) {
      await assert.rejects(reader.read(grant, op, { ...args, ...extra }));
    }
    if ("eventId" in args) {
      const other = { ...identity, oid: "33333333-3333-4333-8333-333333333333" };
      await assert.rejects(reader.read({ ...grant, identity: other }, op, args));
    }
    assert.equal(calls.length, count);
    // v1.0 resources/calendarpermission.md specifies an empty list for
    // recipients and delegates. Do not infer ownership or try another route.
    replies.push({ value: [] });
    const empty = await reader.read(grant, op, args);
    assert.deepEqual(empty, { complete: true, items: [] });
    const target = "/v1.0/users/" + identity.oid + path;
    assert.equal(calls.at(-1)?.pathname, target);
    assert.equal(calls.length, count + 1);
    const detail = op.slice(0, -1);
    await assert.rejects(reader.read(grant, detail, { ...args, permissionId: "Raw=" }));
    assert.equal(calls.length, count + 1);

    // A previously visible entry remains subject to Microsoft's current check.
    replies.push({ value: [{ id: "Role=", emailAddress: { name: "Alex" }, role: "read", isInsideOrganization: false }] });
    const entry = (await reader.read(grant, op, args)).items[0]?.id;
    replies.push(Response.json({ id: "Role=", emailAddress: { name: "PRIVATE" }, role: "read",
      isInsideOrganization: false, isRemovable: true, allowedRoles: ["read"] }, { status: 403 }));
    await assert.rejects(reader.read(grant, detail, { ...args, permissionId: entry }), { code: "provider_error" });
    assert.equal(calls.at(-1)?.pathname, target + "/Role%3D");
    assert.equal(calls.length, count + 3);
  }
});

test("each owned calendar detail revalidates the current selection without disclosing ownership markers", () => {
  const ids = ["calendar.personal.calendar", "calendar.groups.calendar", "calendar.self.calendar", "calendar.self.groupCalendar"];
  const expected = { isSharedWithMe: false, canShare: true, isDefaultCalendar: false };
  for (const id of ids) {
    const read = evidenceReads.find(r => r.right.id === id);
    assert.ok(read);
    assert.equal(read.right.revision, "2");
    assert.deepEqual(read.right.scopes, ["Calendars.ReadBasic"]);
    assert.deepEqual(JSON.parse(read.transport.preconditions).calendarOwner, expected);
    const args = { calendarId: calendar.id, ...("calendarGroupId" in read.operation.example && { calendarGroupId: "Group=" }) };
    const { url, project } = read.plan(args, identity);
    assert.equal(url.searchParams.get("$select"), "id,name,color,isSharedWithMe,canShare,isDefaultCalendar");
    assert.deepEqual(project(calendar), { id: calendar.id, name: calendar.name, color: calendar.color });
    assert.throws(() => project({ ...calendar, id: "Also=" }), { code: "provider_error" });
    for (const [key, value] of Object.entries(expected)) {
      assert.throws(() => project({ ...calendar, [key]: !value }), { code: "unavailable" });
      for (const malformed of [undefined, null, String(value), Number(value)]) {
        assert.throws(() => project({ ...calendar, [key]: malformed }), { code: "provider_error" });
      }
    }
  }
});

test("all eight calendar attachment reads keep bounded document names and substitute unsafe labels", () => {
  const attachments = evidenceReads.filter(r => r.transport.documentation === "event-list-attachments");
  assert.equal(attachments.length, 8);
  for (const read of attachments) {
    assert.equal(read.right.revision, read.right.id === "calendar.groups.attachments" ? "3" : "2");
    assert.deepEqual(read.right.scopes, ["Calendars.Read"]);
    assert.equal(JSON.parse(read.transport.preconditions).calendarAttachmentLabel, "calendar-document-v1");
    const values: Record<string, string> = { calendarGroupId: "Group=", calendarId: calendar.id, eventId: master.id };
    const args = Object.fromEntries(Object.keys(read.operation.example).map(key => [key, values[key]]));
    const { url, project } = read.plan(args, identity);
    assert.equal(url.searchParams.get("$select"), "name,contentType,size,isInline");
    const file = { contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", size: 44, isInline: false };
    for (const name of ["Agenda.pdf", "agenda.txt", "Résumé_会議 2026 (2).DOCX", "Minutes", "a".repeat(251) + ".csv"]) {
      assert.deepEqual(project({ ...file, name, contentBytes: "PRIVATE", sourceUrl: "PRIVATE" }), { ...file, name });
    }
    for (const name of ["", " ", "https://example.com", "www.example.com.pdf", "test@example.com", "javascript:run",
      "<a>link</a>", "&#46;", "%2Ffile", "a/b", "a\\b", "example．com", "link：target", "a\nb", "a\u202eb",
      "a\ufe0fb", "report.pdf.exe", "demo.url", "a".repeat(252) + ".csv"]) {
      assert.deepEqual(project({ ...file, name, contentType: "text/html;url=https://example.com", contentId: "PRIVATE" }),
        { ...file, name: "Attachment name hidden", contentType: null });
    }
  }
});
