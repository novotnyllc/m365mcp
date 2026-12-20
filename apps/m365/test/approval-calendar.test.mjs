import assert from "node:assert/strict";
import { test } from "node:test";
import { client } from "@m365mcp/broker/src/clients.ts";
import { oid, tid } from "@m365mcp/broker/test/flow.mjs";
import { changes, reminderChanges } from "@m365mcp/graph/src/changes/calendar.ts";
import { reads, pendingCalendarReads } from "@m365mcp/graph/src/reads/calendar.ts";
import { approvedChange } from "../src/approval-registrations.ts";
import { release } from "../src/release-selection.ts";
import { setup } from "./effect-fixture.mjs";

const primary = "calendar.personal.default";
const additional = "calendar.personal.calendars";
const dates = { startDateTime: "2030-02-04T09:00:00Z", endDateTime: "2030-02-04T10:00:00Z" };

function fixture(t, named) {
  const calendarId = named ? additional : primary;
  const events = named ? "calendar.personal.namedEvents" : "calendar.personal.events";
  const instances = named ? "calendar.personal.namedInstances" : "calendar.personal.instances";
  const producers = reads.filter(r => [calendarId, events, instances].includes(r.right.id));
  const state = setup(t, producers, changes.map(approvedChange));
  const calendar = { id: "Calendar=", name: "Personal", color: "auto", owner: { address: "owner@example.org" },
    changeKey: "Version1", canEdit: true, canShare: true, isDefaultCalendar: !named, isSharedWithMe: false };
  state.f.tenant.label = "Example organization";
  state.restart();
  state.f.graph = request => request.method === "GET"
    ? Response.json(new URL(request.url).pathname.endsWith("/calendars") ? { value: [calendar] } : calendar)
    : new Response(null, { status: 503 });
  return { ...state, calendar, calendarId, events, instances };
}

for (const named of [false, true]) {
  const prefix = named ? "calendar.named." : "calendar.";
  test(prefix + "invite shows every recipient, weekly date and authenticated identity before sending", async t => {
    const { connect, preview, f, calls, restart, calendarId } = fixture(t, named);
    const op = prefix + "invite";
    const account = await connect([calendarId, op]);
    const ref = (await account.read(calendarId)).items[0].id;
    const args = { calendarId: ref, subject: "Planning <input>", ...dates, weeklyCount: 3, attendees: ["pat@example.org", "team@example.org"] };
    await assert.rejects(account.propose({ op: named ? "calendar.invite" : "calendar.named.invite", args }), /unavailable/);
    const proposal = await account.propose({ op, args });
    for (const [lang, button, warning, repeat] of [
      ["en", "Send meeting invitations", "Distribution lists", "3 occurrences including the first"],
      ["es", "Enviar invitaciones a una reunión", "listas de distribución", "3 veces en total"],
      ["ja", "会議の招待を送信", "配布リスト", "初回を含めて全 3 回"],
    ]) {
      const next = await account.propose({ op, args }, proposal.intentId);
      const page = await preview(next, {}, lang);
      const html = await page.clone().text();
      for (const value of [tid, oid, client, "Example organization", "owner@example.org", repeat, warning, ...args.attendees,
        "2030-02-04, 2030-02-11, 2030-02-18", "2030-02-04T09:00:00Z", "Planning &lt;input&gt;"]) {
        assert.ok(html.includes(value), value);
      }
      const suffix = { en: " (other calendar)", es: " (otro calendario propio)", ja: "（自分の他の予定表）" };
      assert.equal(html.match(/aria-describedby="consequence"[^>]*>([^<]+)<\/button>/)?.[1].trim(), button + (named ? suffix[lang] : ""));
      if (named) {
        assert.match(html, /Other calendar|Otro calendario propio|自分の他の予定表/);
        assert.doesNotMatch(html, /default calendar|calendario predeterminado|既定のカレンダー/i);
      }
      assert.ok(!html.includes(ref));
      if (lang === "ja") assert.match(await (await f.consent(page)).text(), /Unknown.*Outlook/);
    }
    restart();
    assert.equal((await account.propose({ op, args }, proposal.intentId)).status, "Unknown");
    assert.match((await account.status(proposal.intentId)).guidance, /Outlook/);
    assert.equal(calls.filter(request => request.method === "POST").length, 1);
  });

  test(prefix + "appointment cannot send invitations or proceed after ownership changes", async t => {
    const { calendar, connect, preview, calls, f, calendarId } = fixture(t, named);
    const op = prefix + "appointment";
    const account = await connect([calendarId, op, "mail.send"]);
    const ref = (await account.read(calendarId)).items[0].id;
    const args = { calendarId: ref, subject: "Private", ...dates };
    const withGuest = { ...args, attendees: ["guest@example.org"] };
    await assert.rejects(account.propose({ op, args: withGuest }), /invalid_arguments/);
    await assert.rejects(account.propose({ op: prefix + "invite", args: withGuest }), /unavailable/);
    const page = await preview(await account.propose({ op, args }), {}, "es");
    assert.match(await page.clone().text(), /sin enviar invitaciones/);
    if (named) calendar.isSharedWithMe = true;
    else calendar.owner.address = "other@example.org";
    assert.match(await (await f.consent(page)).text(), /Not sent/);
    assert.ok(calls.every(request => request.method === "GET"));
  });

  for (const action of ["accept", "tentativelyAccept", "decline", "cancel", "rescheduleMeeting", "rescheduleAppointment", "deleteAppointment"]) {
    test(prefix + action + " confirms the role, occurrence and exact notice list", async t => {
      const { calendar, f, connect, preview, calls, calendarId, events, instances } = fixture(t, named);
      const op = prefix + action;
      const response = ["accept", "tentativelyAccept", "decline"].includes(action);
      const appointment = action.endsWith("Appointment");
      const update = action.startsWith("reschedule");
      const current = {
        id: "Event=", changeKey: "v1", "@odata.etag": 'W/"v1"', isOrganizer: !response,
        organizer: { emailAddress: response ? { address: "host@example.org" } : calendar.owner },
        responseStatus: { response: response ? "notResponded" : "organizer" }, location: { displayName: "North" },
        isDraft: false, isCancelled: false, isAllDay: false, hideAttendees: false, subject: "Review",
        type: "occurrence", recurrence: null, seriesMasterId: "Series=", originalStart: dates.startDateTime,
        start: { dateTime: "2030-02-04T09:00:00", timeZone: "UTC" }, end: { dateTime: "2030-02-04T10:00:00", timeZone: "UTC" },
        attendees: appointment ? [] : response ? [{ emailAddress: calendar.owner, type: "required" }] : [
          { emailAddress: { address: "pat@example.org" }, type: "required" },
          { emailAddress: { address: "team@example.org" }, type: "optional" },
        ],
      };
      const series = { ...current, type: "seriesMaster", id: current.seriesMasterId, seriesMasterId: null, originalStart: null,
        recurrence: { pattern: { type: "weekly", interval: 1, daysOfWeek: ["monday"], firstDayOfWeek: "sunday" },
          range: { type: "numbered", startDate: "2030-02-04", numberOfOccurrences: 3, recurrenceTimeZone: "UTC" } } };
      f.graph = request => {
        const path = new URL(request.url).pathname;
        if (request.method !== "GET") return new Response(null, { status: 202 });
        if (path.endsWith("/calendars")) return Response.json({ value: [calendar] });
        if (path.endsWith(named ? "/calendars/Calendar%3D" : "/calendar")) return Response.json(calendar);
        if (path.endsWith("/events")) return Response.json({ value: [action === "cancel" ? series : current] });
        if (path.endsWith("/instances")) return Response.json({ value: [current] });
        return Response.json(current);
      };
      const account = await connect([calendarId, events, op, ...(action === "cancel" ? [instances] : [])]);
      const ref = (await account.read(calendarId)).items[0].id;
      const eventId = (await account.read(events, named ? { calendarId: ref } : {})).items[0].id;
      const args = { calendarId: ref, eventId, ...(update && {
        startDateTime: "2030-02-04T11:00:00Z", endDateTime: "2030-02-04T12:00:00Z",
      }) };
      if (action === "cancel") {
        const range = { ...(named ? { calendarId: ref } : {}), eventId, ...dates };
        args.occurrenceId = (await account.read(instances, range)).items[0].id;
      }
      const request = { op, args };
      const proposal = await account.propose(request);
      const change = changes.find(c => c.right.id === op);
      assert.equal(change.right.effect, appointment ? "write" : "send");
      const copy = approvedChange(change);
      for (const lang of ["es", "ja"]) {
        const page = await preview(await account.propose(request, proposal.intentId), {}, lang);
        const html = await page.clone().text();
        assert.ok(html.includes(copy.translations[lang].consequence));
        if (named) assert.match(html, /Otro calendario propio|自分の他の予定表/);
        assert.ok(html.includes(copy.submitLabel[lang]));
        assert.match(html, /Solo esta instancia de la serie Series=|シリーズ Series= のこの回のみ/);
        assert.match(html, /Outlook podría ignorar|バージョン条件を無視/);
        assert.doesNotMatch(html, /Only this occurrence|Current response|Send your response|Same attendees|After approval/);
        if (action === "cancel") {
          assert.ok(html.includes(current.id) && html.includes(current.originalStart));
          assert.ok(!html.includes(args.occurrenceId) && !html.includes(eventId));
        }
        const targets = Array.from(html.matchAll(/(?:Notificar a|通知先)<\/strong><\/dt><dd><pre><bdi>([^<]+)</g), m => m[1]);
        assert.deepEqual(targets, response ? ["host@example.org"] : appointment ? [] : ["pat@example.org", "team@example.org"]);
        if (lang === "ja") {
          if (!response && action !== "cancel") current.changeKey = "v2";
          const result = await (await f.consent(page)).text();
          if (response || action === "cancel") {
            assert.match(result, /Accepted.*Completion is unconfirmed.*Outlook/);
            assert.equal((await account.status(proposal.intentId)).status, "Accepted");
            if (action === "cancel") {
              const write = calls.find(request => request.method === "POST");
              assert.ok(write.url.endsWith("/events/Event%3D/cancel"));
            }
            assert.deepEqual(calls.filter(c => c.method === "POST").map(c => c.headers.get("If-Match")), ['W/"v1"']);
          } else {
            assert.match(result, /Not sent/);
            assert.ok(calls.every(c => c.method === "GET"));
          }
        }
      }
    });
  }
}

for (const change of reminderChanges) {
  const { op, label } = change.operation;
  test(op + " discloses the reminder and timing limits in all three languages and rechecks before dispatch", async t => {
    const view = "calendar.personal.reminders";
    const producers = [...reads.filter(r => r.right.id === primary), ...pendingCalendarReads];
    const selected = release.changes.find(c => c.change === change);
    assert.ok(selected);
    const { connect, preview, f, calls, restart } = setup(t, producers, [selected]);
    const now = Math.floor(Date.now() / 1000) * 1000;
    const at = minutes => new Date(now + minutes * 60000).toISOString().replace(".000Z", "Z");
    const time = minutes => ({ dateTime: at(minutes).slice(0, -1), timeZone: "UTC" });
    const calendar = { id: "Calendar=", name: "Personal", color: "auto", owner: { address: "owner@example.org" },
      changeKey: "Version1", canEdit: true, canShare: true, isDefaultCalendar: true, isSharedWithMe: false };
    const event = { id: "Event=", subject: "Reminder <script>", type: "singleInstance", recurrence: null, isReminderOn: true,
      isCancelled: false, isDraft: false, isAllDay: false, start: time(30), end: time(90), changeKey: "EventVersion", "@odata.etag": '"Tag"' };
    const reminder = { eventId: event.id, eventSubject: event.subject, eventStartTime: event.start, eventEndTime: event.end,
      reminderFireTime: time(-5), changeKey: "FirstReminderVersion", eventWebLink: "PRIVATE" };
    f.graph = request => {
      if (request.method === "POST") return new Response(null);
      const path = new URL(request.url).pathname;
      return Response.json(path.includes("/reminderView(") ? { value: [reminder] } : path.endsWith("/calendar") ? calendar : event);
    };
    const account = await connect([primary, view, op]);
    const calendarId = (await account.read(primary)).items[0].id;
    const eventId = (await account.read(view, { startDateTime: at(-10), endDateTime: at(100) })).items[0].eventId;
    const snooze = op === "calendar.snoozeReminder";
    const args = { calendarId, eventId, ...(snooze && { newReminderTime: at(10) }) };
    const declined = await account.propose({ op, args });
    await f.consent(await preview(declined), [], "cancel");
    assert.equal(calls.filter(r => r.method === "POST").length, 0);
    const proposal = await account.propose({ op, args });
    for (const [lang, expected, caution] of [["en", "Reminder time in UTC", "does not confirm"],
      ["es", "Hora del recordatorio en UTC", "no confirma"], ["ja", "リマインダーの時刻（UTC）", "確認できません"]]) {
      const page = await preview(await account.propose({ op, args }, proposal.intentId), {}, lang);
      const html = await page.clone().text();
      for (const literal of [label[lang], expected, caution, "Reminder &lt;script&gt;", "Event=", "owner@example.org",
        time(-5).dateTime, ...(snooze ? [at(10)] : [])]) assert.ok(html.includes(literal), literal);
      assert.doesNotMatch(html, /FirstReminderVersion|EventVersion|PRIVATE|ref_/);
      if (lang === "ja") {
        if (!snooze) reminder.changeKey = "NewReminderVersion";
        await f.consent(page);
      }
    }
    assert.equal(calls.filter(request => request.method === "POST").length, snooze ? 1 : 0);
    if (snooze) assert.equal((await account.status(proposal.intentId)).status, "Accepted");
    const read = f.graph;
    f.graph = request => {
      if (request.method === "POST") throw Error("response lost");
      return read(request);
    };
    const pending = await account.propose({ op, args });
    await f.consent(await preview(pending));
    restart();
    assert.equal((await account.propose({ op, args }, pending.intentId)).status, "Unknown");
    assert.equal(calls.filter(r => r.method === "POST").length, snooze ? 2 : 1);
  });
}
