import assert from "node:assert/strict";
import test from "node:test";
import { sharedCalendar } from "../src/shared-calendar.ts";

const userId = "11111111-1111-4111-8111-111111111111";
const mail = "organizer@example.test";
const calendarId = "Primary=";
const args = { userId, calendarId };
const time = { dateTime: "string", timeZone: "string" } as const;
const events = {
  op: "calendar.shared.events", topic: "calendar.shared", source: "Calendar", version: "v1.0", target: "users",
  sharedResource: "calendar", scope: "Calendars.Read.Shared", effect: "read", method: "GET", paging: "page",
  path: "/users/{user-id}/calendar/events", operationId: "users.calendar.ListEvents", documentation: "calendar-list-events",
  ids: { "user-id": "userId" }, args: { userId: "guid", calendarId: "id" },
  consumes: {
    userId: { kind: "calendar.sharedPeer", from: ["calendar.shared.lookup"] },
    calendarId: { kind: "calendar.sharedPrimary", from: ["calendar.shared.primary"], parents: ["userId"] },
  },
  produces: { field: "id", kind: "calendar.sharedEvent" },
  fields: { id: "id", subject: { nullable: "string" }, start: time, end: time, type: "string", isAllDay: "boolean", isCancelled: "boolean" },
  label: { en: "List", es: "Ver", ja: "一覧" }, example: args, revision: "1", description: "List events", terms: "events",
} as const;
const calendar = { id: calendarId, owner: { address: mail }, isDefaultCalendar: true,
  canShare: false, isSharedWithMe: false, canViewPrivateItems: false };

test("the direct calendar route requires exact selectors, member and calendar issuers, fields and scope", () => {
  for (const change of [
    { op: "calendar.personal.events" }, { path: "/users/{user-id}/events" }, { operationId: "users.ListEvents" },
    { scope: "Calendars.Read" }, { skipSelect: true }, { fields: { ...events.fields, body: "string" } },
    { consumes: { ...events.consumes, userId: { ...events.consumes.userId, from: ["mail.shared.lookup"] } } },
    { consumes: { ...events.consumes, calendarId: { ...events.consumes.calendarId, parents: [] } } },
  ] as const) assert.throws(() => sharedCalendar({ ...events, ...change }));
  assert.deepEqual(sharedCalendar(events).select, ["sensitivity"]);
});

test("each direct primary calendar check binds the member address and the exact protected calendar", async () => {
  const { probe } = sharedCalendar(events);
  assert.ok(probe);
  const stamp = await probe(args, mail, async url => {
    const request = new URL(url);
    assert.equal(request.origin + request.pathname, "https://graph.microsoft.com/v1.0/users/" + userId + "/calendar");
    assert.deepEqual(Object.fromEntries(request.searchParams), { $select: "id,canViewPrivateItems,owner,canShare,isDefaultCalendar,isSharedWithMe" });
    return calendar;
  });
  assert.notEqual(stamp, await probe(args, mail, async () => ({ ...calendar, canViewPrivateItems: true })));
  for (const change of [{ owner: { address: "other@example.test" } }, { canViewPrivateItems: null },
    { isSharedWithMe: null }, { isDefaultCalendar: false }, { canShare: true }, { id: "Other=" }, { "@odata.nextLink": "next" }])
    await assert.rejects(probe(args, mail, async () => ({ ...calendar, ...change })), { code: "provider_error" });
  await assert.rejects(probe({ userId: "unknown", calendarId }, mail, async () => calendar), { code: "invalid_arguments" });
});

test("only normal events may be projected, even for a delegate allowed to view private items", () => {
  const { check } = sharedCalendar(events);
  const ordinary = { sensitivity: "normal", subject: "Published" };
  const page = { value: [ordinary, ...["private", "personal", "confidential"].map(sensitivity => ({ sensitivity, subject: "SECRET" }))] };
  check(page, args, mail);
  assert.deepEqual(page.value, [ordinary]);
  for (const row of [{}, { sensitivity: "unknown" }, { sensitivity: null }, { sensitivity: "NORMAL" }]) {
    assert.throws(() => check({ value: [ordinary, row] }, args, mail), { code: "provider_error" });
  }
  assert.throws(() => check({ value: [ordinary, { sensitivity: "private" }] }, { ...args, limit: 1 }, mail));
});
