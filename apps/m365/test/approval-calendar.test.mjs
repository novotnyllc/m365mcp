import assert from "node:assert/strict";
import { test } from "node:test";
import { client } from "@m365mcp/broker/src/clients.ts";
import { oid, tid } from "@m365mcp/broker/test/flow.mjs";
import { changes } from "@m365mcp/graph/src/changes/calendar.ts";
import { reads } from "@m365mcp/graph/src/reads/calendar.ts";
import { approvedChange } from "../src/approval-registrations.ts";
import { setup } from "./effect-fixture.mjs";

const calendarId = "calendar.personal.default";
const dates = { startDateTime: "2030-02-04T09:00:00Z", endDateTime: "2030-02-04T10:00:00Z" };

function fixture(t) {
  const producer = reads.find(r => r.right.id === calendarId);
  const state = setup(t, [producer], changes.map(approvedChange));
  const calendar = { id: "Calendar=", name: "Personal", color: "auto", owner: { address: "owner@example.org" },
    changeKey: "Version1", canEdit: true, canShare: true, isDefaultCalendar: true, isSharedWithMe: false };
  state.f.tenant.label = "Example organization";
  state.restart();
  state.f.graph = request => request.method === "GET" ? Response.json(calendar) : new Response(null, { status: 503 });
  return { ...state, calendar };
}

test("calendar invitations show every recipient, weekly date and authenticated identity before sending", async t => {
  const { connect, preview, f, calls, restart } = fixture(t);
  const op = "calendar.invite";
  const account = await connect([calendarId, op]);
  const ref = (await account.read(calendarId)).items[0].id;
  const args = { calendarId: ref, subject: "Planning <input>", ...dates, weeklyCount: 3, attendees: ["pat@example.org", "team@example.org"] };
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
    assert.equal(html.match(/aria-describedby="consequence"[^>]*>([^<]+)<\/button>/)?.[1].trim(), button);
    assert.ok(!html.includes(ref));
    if (lang === "ja") assert.match(await (await f.consent(page)).text(), /Unknown.*Outlook/);
  }
  restart();
  assert.equal((await account.propose({ op, args }, proposal.intentId)).status, "Unknown");
  assert.match((await account.status(proposal.intentId)).guidance, /Outlook/);
  assert.equal(calls.filter(request => request.method === "POST").length, 1);
});

test("an appointment cannot send invitations even with mail send, or proceed after owner changes", async t => {
  const { calendar, connect, preview, calls, f } = fixture(t);
  const op = "calendar.appointment";
  const account = await connect([calendarId, op, "mail.send"]);
  const ref = (await account.read(calendarId)).items[0].id;
  const args = { calendarId: ref, subject: "Private", ...dates };
  const withGuest = { ...args, attendees: ["guest@example.org"] };
  await assert.rejects(account.propose({ op, args: withGuest }), /invalid_arguments/);
  await assert.rejects(account.propose({ op: "calendar.invite", args: withGuest }), /unavailable/);
  const page = await preview(await account.propose({ op, args }), {}, "es");
  assert.match(await page.clone().text(), /sin enviar invitaciones/);
  calendar.owner.address = "other@example.org";
  assert.match(await (await f.consent(page)).text(), /Not sent/);
  assert.ok(calls.every(request => request.method === "GET"));
});
