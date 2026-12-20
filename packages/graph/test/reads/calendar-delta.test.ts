import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { calendarDeltaSpecs } from "../../src/calendar-delta.ts";
import { defineRead } from "../../src/contracts.ts";
import { reads } from "../../src/reads/calendar.ts";
import { calendarDeltaReads } from "../../src/reads/calendar-delta.ts";
import { MailReader, pageExpiry, type GraphGrant } from "../../src/transport.ts";

const identity = { oid: "11111111-1111-4111-8111-111111111111", tid: "22222222-2222-4222-8222-222222222222" };
const range = { startDateTime: "2030-02-04T00:00:00Z", endDateTime: "2030-02-05T00:00:00Z" };
const calendar = { id: "Calendar=", name: "Practice", color: "lightBlue", isSharedWithMe: false, canShare: true, isDefaultCalendar: false };
const slot = { start: { dateTime: "2030-02-04T09:00:00.0000000", timeZone: "UTC" },
  end: { dateTime: "2030-02-04T10:00:00.0000000", timeZone: "UTC" } };
const master = { type: "seriesMaster", ...slot };
const exception = { type: "exception", ...slot, subject: "Practice", originalStart: "2030-02-04T08:00:00Z", isCancelled: false };
const origin = "https://graph.microsoft.com/";
const routes = [
  ["calendars", "v1.0", "/calendars/delta", { name: calendar.name, color: calendar.color }],
  ["mailboxEvents", "beta", "/events/delta", master],
  ["defaultEvents", "beta", "/calendar/events/delta", master],
  ["namedEvents", "beta", "/calendars/Calendar%3D/events/delta", master],
  ["groupedEvents", "beta", "/calendarGroups/Group%3D/calendars/Calendar%3D/events/delta", master],
  ["view", "v1.0", "/calendarView/delta", exception],
  ["namedView", "beta", "/calendars/Calendar%3D/calendarView/delta", exception],
] as const;

function setup(t: TestContext) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const store = new Map<string, string>();
  const contracts = [...reads, ...calendarDeltaReads];
  const reader = new MailReader(() => ({
    async get(_, key) { return store.get(key); },
    async put(_, value, _expires, check) {
      check();
      const token = crypto.randomUUID();
      store.set(token, value);
      return token;
    },
  }), { exec(query, ...args) { return db.prepare(query).all(...args); } }, contracts);
  const grant: GraphGrant = {
    identity, clientId: "client", lineage: "line", generation: 1, revision: 1, rev: "rev", policyVersion: "one",
    rights: contracts.map(c => c.right), recheck() {}, dispatch(_, prepare) { return prepare("synthetic")(); },
  };
  const calls: Request[] = [], replies: unknown[] = [];
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    calls.push(request);
    assert.equal(request.method, "GET");
    assert.equal(request.redirect, "manual");
    assert.equal(request.body, null);
    assert.ok(replies.length);
    return Response.json(replies.shift());
  });
  async function pick(grouped: boolean, id = calendar.id) {
    const parents: Record<string, unknown> = {};
    if (grouped) {
      replies.push({ value: [{ id: "Group=", name: "Group" }] });
      parents.calendarGroupId = (await reader.read(grant, "calendar.groups.list", {})).items[0]?.id;
    }
    replies.push({ value: [{ ...calendar, id }] });
    const page = await reader.read(grant, grouped ? "calendar.groups.calendars" : "calendar.personal.calendars", parents);
    return { args: { ...parents, calendarId: page.items[0]?.id }, expires: pageExpiry(page) };
  }
  return { reader, grant, calls, replies, pick };
}

for (const self of [false, true]) for (const [name, version, path, visible] of routes) {
  const op = (self ? "calendar.selfDelta." : "calendar.delta.") + name;
  test(op + " binds initial request, continuation phase, interval, subject and short-lived markers", async t => {
    const { reader, grant, calls, replies, pick } = setup(t);
    const named = path.includes("Calendar%3D");
    const grouped = name === "groupedEvents";
    const window = path.includes("calendarView");
    const parent = named ? await pick(grouped) : undefined;
    const args = { ...parent?.args, ...(window && range) };
    const base = origin + version + (self ? "/users/" + identity.oid : "/me") + path;
    const next = base.replaceAll("%3D", "=") + "?$skiptoken=SECRET%2B";
    const delta = base + "?%24deltatoken=NEXT%2F9";
    const value = [{ id: "EVENT=", body: "PRIVATE", webLink: "PRIVATE", subject: "PRIVATE", ...visible }];
    replies.push({ value, "@odata.nextLink": next });
    const first = await reader.read(grant, op, args);
    const request = calls.at(-1)!;
    const url = new URL(request.url);
    assert.equal(url.origin + url.pathname, base);
    assert.equal(request.headers.get("Prefer"), "odata.maxpagesize=10");
    assert.equal(request.headers.get("Content-Type"), "application/json");
    assert.deepEqual(Object.fromEntries(url.searchParams), window ? range : name === "calendars" ? { $select: "id,name,color" } : {});
    assert.ok(first.cursor && !first.complete && !first.deltaCursor);
    if (parent) assert.ok(pageExpiry(first) <= parent.expires);
    const marker = first.items[0]?.marker;
    assert.match(String(marker), /^change_[\w-]{43}$/);
    assert.deepEqual(first.items, [{ marker, removed: false, ...visible }]);
    assert.doesNotMatch(JSON.stringify(first), /SECRET|PRIVATE|EVENT=|https:|Calendar=|Group=/);
    const swapped = named ? await pick(grouped, "Other=") : undefined;
    const count = calls.length;
    for (const change of [{ generation: 2 }, { identity: { ...identity, oid: identity.tid } },
      { rights: grant.rights.filter(r => r.id !== op) }]) {
      await assert.rejects(reader.read({ ...grant, ...change }, op, args, first.cursor));
    }
    for (const changed of [{ userId: identity.oid }, { limit: 5 }, ...(swapped ? [swapped.args, { calendarId: calendar.id }] : []),
      ...(window ? [{ endDateTime: "2030-02-06T00:00:00Z" }, { endDateTime: "2030-04-06T00:00:00Z" }] : [])]) {
      await assert.rejects(reader.read(grant, op, { ...args, ...changed }, first.cursor));
    }
    assert.equal(calls.length, count);
    replies.push({ value, "@odata.deltaLink": delta });
    const last = await reader.read(grant, op, args, first.cursor);
    assert.equal(calls.at(-1)?.url, next);
    assert.ok(last.complete && last.deltaCursor && !last.cursor);
    assert.equal(last.items[0]?.marker, marker);
    replies.push({ value: [{ id: "EVENT=", "@removed": { reason: "deleted" }, subject: "PRIVATE" }], "@odata.deltaLink": delta });
    const removal = await reader.read(grant, op, args, last.deltaCursor);
    assert.equal(calls.at(-1)?.url, delta);
    assert.equal(removal.items[0]?.marker, marker);
    assert.equal(removal.items[0]?.removed, true);
    assert.doesNotMatch(JSON.stringify(removal), /PRIVATE|NEXT|EVENT=|https:/);
    assert.equal(pageExpiry(removal), pageExpiry(first));
    replies.push({ value, "@odata.deltaLink": delta });
    assert.notEqual((await reader.read(grant, op, args)).items[0]?.marker, marker);
  });
}

test("calendar delta refuses incomplete pages, conflicting times and manufactured state links", async t => {
  const { reader, grant, replies, calls } = setup(t);
  const op = "calendar.delta.view";
  const path = origin + "v1.0/me/calendarView/delta";
  const link = path + "?$deltatoken=abc";
  const event = { id: "EVENT=", ...exception };
  for (const page of [{}, { "@odata.deltaLink": link, "@odata.nextLink": path + "?$skiptoken=a" },
    { "@odata.nextLink": link }, { "@odata.deltaLink": link + "&$select=id" },
    { "@odata.deltaLink": link.replace("/me/", "/users/" + identity.oid + "/") },
    ...[{ id: "../" }, { type: "seriesMaster" }, { originalStart: null }, { "@odata.type": "#microsoft.graph.message" },
      { start: { ...slot.start, TimeZone: "UTC" } }, { "@removed": { reason: "unknown" } }].map(change =>
        ({ "@odata.deltaLink": link, value: [{ ...event, ...change }] }))]) {
    replies.push({ value: [event], ...page });
    await assert.rejects(reader.read(grant, op, range), { code: "provider_error" });
  }
  const count = calls.length;
  await assert.rejects(reader.read(grant, op, { ...range, endDateTime: "2030-03-30T00:00:00Z" }));
  await assert.rejects(reader.read({ ...grant, identity: { ...identity, oid: "invalid" } }, "calendar.selfDelta.view", range));
  assert.equal(calls.length, count);
});

test("calendar delta compiler reserves operation names, signed-in paths, parent proofs and page policy", () => {
  assert.equal(calendarDeltaReads.length, 14);
  for (const { descriptor } of calendarDeltaSpecs()) {
    const example = {
      ...(descriptor.path.includes("{calendarGroup-id}") && { calendarGroupId: "Group=" }),
      ...(descriptor.path.includes("{calendar-id}") && { calendarId: "Calendar=" }),
      ...(descriptor.path.endsWith("/calendarView/delta") && range),
    };
    const spec = { ...descriptor, label: { en: "Test", es: "Test", ja: "Test" }, terms: "test", description: "Test", example };
    assert.doesNotThrow(() => defineRead(spec));
    for (const override of [{ skipTop: undefined }, { scope: "Calendars.Read.Shared" }, { outlookDelta: undefined },
      { fields: { webLink: "string" } }, { path: "/users/{user-id}/events/delta" }, { ownCalendar: descriptor.target === "me" ? true : undefined }] as const) {
      if ("path" in override && override.path === descriptor.path) continue;
      assert.throws(() => defineRead({ ...spec, ...override }));
    }
  }
});
