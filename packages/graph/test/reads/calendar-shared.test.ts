import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { calendarMemberLookup, sharedCalendarReads, pendingSharedCalendarReads } from "../../src/reads/calendar-shared.ts";
import { reads as personal } from "../../src/reads/calendar.ts";
import { memberLookup } from "../../src/reads/mail-shared.ts";
import { MailReader, type GraphGrant, type Page } from "../../src/transport.ts";

const lookup = "calendar.shared.lookup";
const primary = "calendar.shared.primary";
const events = "calendar.shared.events";
const event = "calendar.shared.event";
const identity = { tid: "11111111-1111-4111-8111-111111111111", oid: "22222222-2222-4222-8222-222222222222" };
const member = {
  id: "33333333-3333-4333-8333-333333333333", displayName: "Pat", mail: "pat@example.test",
  userType: "Member", creationType: null, externalUserState: null, accountEnabled: true,
};
const other = { ...member, mail: "alex@example.test", id: "44444444-4444-4444-8444-444444444444" };
const calendar = { id: "Primary=", name: "Calendar", isDefaultCalendar: true, canShare: false,
  canViewPrivateItems: true, isSharedWithMe: true, owner: { address: member.mail } };
const summary = { id: "Event=", subject: "Staff meeting", type: "singleInstance", isAllDay: false, isCancelled: false,
  start: { dateTime: "2030-02-04T09:00:00", timeZone: "UTC" }, end: { dateTime: "2030-02-04T10:00:00", timeZone: "UTC" } };
const row = { ...summary, sensitivity: "normal", showAs: "busy", originalStart: null,
  body: { content: "SECRET" }, attendees: ["SECRET"], organizer: "SECRET", location: { displayName: "SECRET" } };
const restricted = ["private", "personal", "confidential"].map(sensitivity =>
  ({ ...row, id: "HIDDEN", subject: "SECRET", sensitivity }));
const userPath = "/v1.0/users/" + member.id;
const calendarPath = userPath + "/calendar";
const memberSelect = "userType,externalUserState,creationType,accountEnabled";
const calendarSelect = "canViewPrivateItems,owner,canShare,isDefaultCalendar,isSharedWithMe";
const eventSelect = "id,subject,start,end,type,isAllDay,isCancelled";
const reads = [calendarMemberLookup, ...sharedCalendarReads];

function reference(page: Page) {
  const key = page.items[0]?.id;
  assert.ok(typeof key === "string" && key.startsWith("ref_"));
  return key;
}

function fixture(t: TestContext) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const store = new Map<string, string>();
  const all = [...reads, ...pendingSharedCalendarReads, ...personal, memberLookup];
  const reader = new MailReader(() => ({
    async get(_, key) { return store.get(key); },
    async put(_, value, _expires, recheck) {
      recheck();
      assert.doesNotMatch(value, /SECRET|HIDDEN|pat@example|Staff meeting/);
      const key = crypto.randomUUID();
      store.set(key, value);
      return key;
    },
  }), { exec(query, ...params) { return db.prepare(query).all(...params); } }, all);
  const authorities: string[] = [];
  const grant: GraphGrant = {
    identity, clientId: "client", lineage: "family", generation: 1, revision: 1, rev: "current",
    rights: all.map(entry => entry.right), policyVersion: "policy", recheck() {},
    dispatch(id, prepare) { authorities.push(id); return prepare("synthetic")(); },
  };
  const calls: Request[] = [];
  const replies: object[] = [];
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    calls.push(request);
    const result = replies.shift();
    assert.ok(result, "unexpected dispatch");
    return result instanceof Response ? result : Response.json(result);
  });
  async function select(peer = member) {
    replies.push({ value: [peer] });
    const page = await reader.read(grant, lookup, { email: peer.mail });
    const userId = reference(page);
    assert.deepEqual(page.items, [{ id: userId, displayName: peer.displayName, mail: peer.mail }]);
    return { userId };
  }
  async function locate(peer = member, access = calendar) {
    const user = await select(peer);
    replies.push(peer, { ...access, owner: { address: peer.mail } }, peer);
    const page = await reader.read(grant, primary, user);
    const calendarId = reference(page);
    assert.deepEqual(page.items, [{ id: calendarId, name: access.name, canViewPrivateItems: access.canViewPrivateItems }]);
    return { ...user, calendarId };
  }
  function respond(data: object, access = calendar) {
    replies.push(member, access, data, access, member);
  }
  async function list(type = "singleInstance") {
    const args = await locate();
    respond({ value: [{ ...row, type }, ...restricted] });
    const page = await reader.read(grant, events, args);
    const eventId = reference(page);
    assert.deepEqual(page.items, [{ ...summary, type, id: eventId }]);
    return { ...args, eventId };
  }
  return { reader, grant, calls, replies, store, authorities, select, locate, list, respond };
}

test("delegated reads verify the selected member and primary calendar around each event request", async t => {
  const { reader, grant, calls, authorities, list, respond } = fixture(t);
  assert.deepEqual(reads.map(r => r.right.id), [lookup, primary, events, event]);
  for (const { right } of reads) {
    assert.equal(right.effect, "read");
    assert.deepEqual(right.scopes, [right.id === lookup ? "User.Read.All" : "Calendars.Read.Shared"]);
  }
  const args = await list();
  respond(row);
  const page = await reader.read(grant, event, args);
  assert.deepEqual(page.items, [{ ...summary, id: args.eventId, showAs: "busy", originalStart: null }]);
  assert.deepEqual(authorities, [lookup, lookup, primary, lookup, lookup, primary, events, primary, lookup,
    lookup, primary, event, primary, lookup]);
  assert.equal(calls.length, authorities.length);
  for (const [i, request] of calls.entries()) {
    assert.equal(request.method, "GET");
    assert.equal(request.redirect, "manual");
    assert.equal(request.body, null);
    const url = new URL(request.url);
    assert.equal(url.origin, "https://graph.microsoft.com");
    const query = Object.fromEntries(url.searchParams);
    if (i === 0) {
      assert.equal(url.pathname, "/v1.0/users");
      assert.deepEqual(query, { $select: "id,displayName,mail," + memberSelect, $top: "2", $filter: "mail eq 'pat@example.test'" });
    } else if (authorities[i] === lookup) {
      assert.equal(url.pathname, userPath);
      assert.deepEqual(query, { $select: "id,mail," + memberSelect });
    } else if (authorities[i] === primary) {
      assert.equal(url.pathname, calendarPath);
      assert.deepEqual(query, { $select: (i === 2 ? "id,name," : "id,") + calendarSelect });
    } else if (authorities[i] === events) {
      assert.equal(url.pathname, calendarPath + "/events");
      assert.deepEqual(query, { $select: eventSelect + ",sensitivity", $top: "5" });
    } else {
      assert.equal(url.pathname, calendarPath + "/events/Event%3D");
      assert.deepEqual(query, { $select: eventSelect + ",showAs,originalStart,sensitivity" });
    }
  }
});

test("a raw selector, personal event, mailbox proof or different member cannot replace a delegated parent", async t => {
  const { reader, grant, calls, list, locate, replies } = fixture(t);
  const selected = await list();
  const peer = await locate(other);
  replies.push({ value: [member] }, { value: [row] });
  const mail = reference(await reader.read(grant, memberLookup.right.id, { email: member.mail }));
  const personalId = reference(await reader.read(grant, "calendar.personal.events", {}));
  const before = calls.length;
  for (const change of [peer, { userId: peer.userId }, { calendarId: peer.calendarId }, { userId: member.id },
    { userId: mail }, { eventId: personalId }, { calendarId: calendar.id }, { eventId: row.id }, { email: other.mail }])
    await assert.rejects(reader.read(grant, event, { ...selected, ...change }), { code: "invalid_arguments" });
  await assert.rejects(reader.read(grant, "calendar.personal.event", { eventId: selected.eventId }), { code: "invalid_arguments" });
  await assert.rejects(reader.read(grant, "calendar.personal.namedEvents", { calendarId: selected.calendarId }), { code: "invalid_arguments" });
  for (const issuer of [lookup, primary, events, event]) {
    const rights = grant.rights.filter(r => r.id !== issuer);
    await assert.rejects(reader.read({ ...grant, rights }, event, selected), { code: "unavailable" });
  }
  assert.equal(calls.length, before);
});

test("delegation is checked independently of permission to see private events", async t => {
  const { reader, grant, locate, respond, replies, store } = fixture(t);
  for (const canViewPrivateItems of [false, true]) {
    const access = { ...calendar, canViewPrivateItems, isSharedWithMe: false };
    const args = await locate(member, access);
    respond({ value: [...restricted, row] }, access);
    const page = await reader.read(grant, events, args);
    const eventId = reference(page);
    assert.deepEqual(page.items, [{ ...summary, id: eventId }]);
    const saved = store.size;
    for (const sensitivity of ["personal", "private", "confidential", "unknown", null]) {
      respond({ ...row, sensitivity }, access);
      await assert.rejects(reader.read(grant, event, { ...args, eventId }));
      replies.length = 0;
      assert.equal(store.size, saved);
    }
    respond({ value: [row, { ...row, sensitivity: null }] }, access);
    await assert.rejects(reader.read(grant, events, args));
    replies.length = 0;
    assert.equal(store.size, saved);
  }
});

test("changed membership, owner, calendar or privacy flags block release without fallback", async t => {
  const { reader, grant, calls, replies, store, locate } = fixture(t);
  const args = await locate();
  const saved = store.size;
  for (const change of [{ accountEnabled: false }, { mail: other.mail }, { userType: "Guest" }]) {
    replies.push(member, calendar, { value: [row] }, calendar, { ...member, ...change });
    await assert.rejects(reader.read(grant, events, args));
    replies.length = 0;
  }
  for (const change of [{ id: "Wrong=" }, { canViewPrivateItems: false }, { isSharedWithMe: false },
    { isDefaultCalendar: false }, { canShare: true }, { owner: { address: other.mail } }]) {
    replies.push(member, calendar, { value: [row] }, { ...calendar, ...change }, member);
    await assert.rejects(reader.read(grant, events, args));
    replies.length = 0;
  }
  for (const invalid of [{ ...member, accountEnabled: false }, { ...member, externalUserState: "Accepted" },
    { ...member, id: identity.oid }, { ...member, userType: "Guest" }]) {
    replies.push({ value: [invalid] });
    await assert.rejects(reader.read(grant, lookup, { email: member.mail }));
  }
  const before = calls.length;
  replies.push(member, calendar, Response.json({ error: { code: "ErrorItemNotFound" } }, { status: 404 }));
  await assert.rejects(reader.read(grant, events, args));
  assert.equal(calls.length, before + 3);
  assert.ok(calls.every(request => new URL(request.url).pathname.startsWith("/v1.0/users")));
  assert.equal(store.size, saved);
});

test("a filtered page still advances the original cursor and verifies the same parents on continuation", async t => {
  const { reader, grant, calls, replies, locate, respond } = fixture(t);
  const args = { ...await locate(), limit: 1 };
  const next = new URL("https://graph.microsoft.com" + calendarPath + "/events");
  next.searchParams.set("$select", eventSelect + ",sensitivity");
  next.searchParams.set("$top", "1");
  next.searchParams.set("$skip", "1");
  respond({ value: [restricted[0]], "@odata.nextLink": next.href });
  const page = await reader.read(grant, events, args);
  assert.deepEqual(page.items, []);
  assert.ok(page.cursor && !page.complete);
  const before = calls.length;
  respond({ value: [row] });
  const second = await reader.read(grant, events, args, page.cursor);
  assert.deepEqual(second.items, [{ ...summary, id: reference(second) }]);
  assert.equal(calls.length, before + 5);
  assert.equal(calls.at(-3)?.url, next.href);
  assert.equal(replies.length, 0);
});

const range = { startDateTime: "2030-02-04T00:00:00Z", endDateTime: "2030-02-05T00:00:00Z" };
const expanded = { subject: "Staff meeting", type: "exception", start: summary.start, end: summary.end,
  isAllDay: false, isCancelled: false, originalStart: "2030-02-04T08:00:00Z" };
const instance = { ...row, ...expanded, id: "Exception=", seriesMasterId: summary.id };

for (const [op, series] of [["calendar.shared.view", false], ["calendar.shared.instances", true]] as const) {
  test(op + " checks both parents before and after the bounded page and emits no event IDs", async t => {
    const { reader, grant, calls, authorities, respond, locate, list } = fixture(t);
    const args = { ...(series ? await list("seriesMaster") : await locate()), ...range };
    respond({ value: [instance, ...restricted] });
    const page = await reader.read(grant, op, args);
    assert.deepEqual(page.items, [expanded]);
    assert.doesNotMatch(JSON.stringify(page), /SECRET|HIDDEN|Exception=|Event=|ref_/);
    assert.deepEqual(authorities.slice(-5), [lookup, primary, op, primary, lookup]);
    const url = new URL(calls.at(-3)?.url ?? "");
    assert.equal(url.pathname, calendarPath + (series ? "/events/Event%3D/instances" : "/calendarView"));
    assert.deepEqual(Object.fromEntries(url.searchParams), { ...range,
      $select: "subject,start,end,type,isAllDay,isCancelled,originalStart,sensitivity" + (series ? ",seriesMasterId" : ""), $top: "5" });
    const before = calls.length;
    for (const invalid of [{ endDateTime: "2030-03-09T00:00:00Z" }, { startDateTime: range.endDateTime },
      { userId: member.id }, { calendarId: calendar.id }, { eventId: summary.id }, { sensitivity: "private" }]) {
      await assert.rejects(reader.read(grant, op, { ...args, ...invalid }));
    }
    const peer = await locate(other);
    const after = calls.length;
    assert.equal(after, before + 4);
    await assert.rejects(reader.read(grant, op, { ...args, calendarId: peer.calendarId }));
    if (series) await assert.rejects(reader.read(grant, op, { ...args, ...peer }));
    assert.equal(calls.length, after);
  });

  test(op + " blocks unrecognized sensitivity, unexpected item types, series mismatches and permission drift", async t => {
    const { reader, grant, replies, respond, locate, list } = fixture(t);
    const args = { ...(series ? await list("seriesMaster") : await locate()), ...range };
    for (const invalid of [{ sensitivity: undefined }, { sensitivity: "unknown" }, { type: "seriesMaster" },
      ...(series ? [{ seriesMasterId: "Other=" }, { seriesMasterId: undefined }, { type: "singleInstance" }] : [])]) {
      respond({ value: [{ ...instance, ...invalid }] });
      await assert.rejects(reader.read(grant, op, args));
      replies.length = 0;
    }
    replies.push(member, calendar, { value: [instance] }, { ...calendar, canViewPrivateItems: false }, member);
    await assert.rejects(reader.read(grant, op, args));
  });
}

test("shared calendar filtering never returns hidden counts or advances an invalid continuation", async t => {
  const { reader, grant, locate, respond, store } = fixture(t);
  const args = await locate();
  const size = store.size;
  respond({ value: restricted, "@odata.count": 123 });
  assert.deepEqual(await reader.read(grant, events, args), { items: [], complete: true });
  assert.equal(store.size, size);

  const next = new URL("https://graph.microsoft.com" + calendarPath + "/events");
  next.searchParams.set("$select", eventSelect + ",sensitivity");
  next.searchParams.set("$top", "5");
  next.searchParams.set("$skip", "4");
  respond({ value: restricted, "@odata.nextLink": next.href.replace(member.id, other.id) });
  await assert.rejects(reader.read(grant, events, args), { code: "provider_error" });
  assert.equal(store.size, size);

  respond({ value: [row, ...restricted], "@odata.nextLink": next.href, "@odata.count": 123 });
  const page = await reader.read(grant, events, args);
  assert.ok(page.cursor);
  assert.deepEqual(page, { items: [{ ...summary, id: reference(page) }], cursor: page.cursor, complete: false });
});
