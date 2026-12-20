import assert from "node:assert/strict";
import test from "node:test";
import { oid } from "@m365mcp/broker/test/flow.mjs";
import { changes, heldChanges } from "@m365mcp/graph/src/changes/meetings.ts";
import { reads } from "@m365mcp/graph/src/reads/meetings.ts";
import { evidenceChanges, extraChanges } from "@m365mcp/graph/src/registry.ts";
import { approvedChange } from "../src/approval-registrations.ts";
import { meetingApproval, meetingField } from "../src/approval-meetings.ts";
import { compileSelection } from "../src/registration.ts";
import { setup } from "./effect-fixture.mjs";

const [create, options] = changes;
const find = reads.find(c => c.right.id === "meetings.online.find");
const request = { op: create.right.id, args: {
  subject: "Review <agenda> & budget", startDateTime: "2030-02-04T09:00:00Z", endDateTime: "2030-02-04T10:00:00Z",
} };
const owner = { organizer: { identity: { user: { id: oid } } }, attendees: [] };
const meeting = { id: "MeetingId=", ...request.args, joinWebUrl: "https://teams.example/join", participants: owner,
  joinMeetingIdSettings: { joinMeetingId: "123456789", passcode: "never-disclose" }, allowedPresenters: "everyone",
  allowRecording: true, recordAutomatically: true, allowTranscription: false };
const secrets = /teams\.example|MeetingId=|123456789|never-disclose|<agenda>|ref_/;

test("meeting approvals are exact and cannot enable the held contracts", () => {
  assert.deepEqual(changes.map(c => c.right.id), ["meetings.online.create", "meetings.online.options"]);
  for (const change of changes) {
    assert.ok(evidenceChanges.includes(change));
    assert.ok(!extraChanges.includes(change));
    assert.throws(() => compileSelection({ reads: [find], changes: [change] }), /Unreviewed registration/);
    assert.throws(() => approvedChange({ ...change }), /Unreviewed/);
    assert.equal(approvedChange(change).scope, "personal");
    assert.deepEqual(change.right.scopes, ["OnlineMeetings.ReadWrite"]);
  }
  for (const pair of ["true", "true → 1", "false → null", "null → \"everyone\""]) {
    assert.throws(() => meetingField({ label: "allowRecording", value: pair }, "ja", ""));
  }
  assert.throws(() => meetingField({ label: "unreviewed", value: "true" }, "es", ""));
});

const translations = [
  ["en", /Subject.*Time in UTC.*Calendar.*Not added to any calendar.*Invitations.*None/, /no one is invited.*transcripts/,
    /Organizer.*You.*Allow recording.*Yes.*No.*Allow transcription.*Record automatically.*Who can present.*Everyone.*Organizer only/,
    /simultaneous change.*no atomic version check/],
  ["es", /Asunto.*Horario en UTC.*Calendario.*No se añade a ningún calendario.*Invitaciones.*Ninguna/, /invitará a nadie.*transcripciones/,
    /Organizador.*Tú.*Permitir grabaciones.*Sí.*No.*Permitir transcripciones.*Grabar automáticamente.*Quién puede presentar.*Todos.*Solo el organizador/,
    /cambio simultáneo.*versión atómica/],
  ["ja", /件名.*日時（UTC）.*予定表.*どの予定表にも追加しません.*招待.*なし/, /招待も送信されません.*文字起こし/,
    /主催者.*自分.*録画を許可.*はい.*いいえ.*文字起こしを許可.*自動録画.*発表できる人.*全員.*主催者のみ/,
    /同時編集.*バージョンの一致/],
];

for (const [lang, fields, impact, optionFields, concurrent] of translations) {
  test("standalone meeting " + lang + " approves exact UTC times without sending invitations", async t => {
    const approved = approvedChange(create);
    const { f, connect, preview, restart, calls } = setup(t, [], [approved]);
    const account = await connect([create.right.id]);
    const pending = await account.propose(request);
    const page = await preview(pending, {}, lang);
    const html = await page.clone().text();
    assert.match(html, fields);
    assert.match(html, impact);
    assert.match(html, /Review &lt;agenda&gt; &amp; budget.*2030-02-04T09:00:00Z – 2030-02-04T10:00:00Z/);
    assert.ok(html.includes(approved.submitLabel[lang]));
    assert.doesNotMatch(html, secrets);
    assert.equal(calls.length, 0);
    f.graph = () => Response.json(meeting, { status: 201 });
    const receipt = await f.consent(page, [], "allow", { "Accept-Language": lang, Accept: "text/html" });
    assert.doesNotMatch(await receipt.text(), secrets);
    restart();
    const result = await account.propose(request, pending.intentId);
    assert.equal(result.status, "Completed");
    assert.doesNotMatch(JSON.stringify(result), secrets);
    assert.equal(calls.length, 1);
    assert.equal(calls[0].method, "POST");
    assert.equal(calls[0].url, "https://graph.microsoft.com/v1.0/me/onlineMeetings");
    assert.deepEqual(await calls[0].json(), request.args);
  });

  test("meeting options " + lang + " show exact old and new settings and stop on stale review", async t => {
    const approved = approvedChange(options);
    const { f, connect, preview, calls } = setup(t, [find], [approved]);
    const account = await connect([find.right.id, options.right.id]);
    f.graph = () => Response.json({ value: [meeting] });
    const { items } = await account.read(find.right.id, { joinMeetingId: "123456789" });
    f.graph = () => Response.json(meeting);
    const pending = await account.propose({ op: options.right.id, args: {
      meetingId: items[0].id, allowRecording: false, allowTranscription: true, recordAutomatically: false, allowedPresenters: "organizer",
    } });
    const page = await preview(pending, {}, lang);
    const html = await page.clone().text();
    assert.match(html, optionFields);
    assert.match(html, concurrent);
    assert.ok(html.includes(approved.submitLabel[lang]));
    assert.doesNotMatch(html, secrets);
    f.graph = () => Response.json({ ...meeting, allowRecording: false });
    await f.consent(page);
    assert.equal((await account.status(pending.intentId)).status, "NotSent");
    assert.ok(calls.every(c => c.method === "GET"));
  });
}

test("missing attendee evidence cannot produce a confirmed receipt or automatic replay", async t => {
  const { f, connect, preview, restart, calls } = setup(t, [], [approvedChange(create)]);
  const account = await connect([create.right.id]);
  const pending = await account.propose(request);
  const page = await preview(pending);
  f.graph = () => Response.json({ ...meeting, participants: { organizer: owner.organizer } }, { status: 201 });
  await f.consent(page);
  restart();
  assert.equal((await account.propose(request, pending.intentId)).status, "Unknown");
  assert.equal(calls.length, 1);
});
test("option timing follows the pinned in-progress table and the old notification promise is gone", () => {
  for (const [label, value, lang, expected] of [
    ["allowRecording in progress", "Applies", "es", { label: "Permitir grabaciones durante una reunión en curso", value: "Se aplica" }],
    ["recordAutomatically in progress", "Does not apply", "ja", { label: "開催中の会議：自動録画", value: "適用されません" }],
    ["allowedPresenters in progress", "Applies", "en", { label: "Who can present during a meeting in progress", value: "Applies" }],
  ]) assert.deepEqual(meetingField({ label, value }, lang, ""), expected);
  for (const [label, value] of [["recordAutomatically in progress", "Applies"], ["allowRecording in progress", "Does not apply"],
    ["subject in progress", "Applies"], ["allowRecording in progress", "Maybe"]]) {
    assert.throws(() => meetingField({ label, value }, "en", ""), /Unreviewed meeting/);
  }
  const copy = approvedChange(options).translations;
  assert.doesNotMatch(copy.es.consequence + copy.ja.consequence + options.guidance.consequence,
    /No se enviarán notificaciones|通知は送信されません|No one is notified/);
  assert.match(copy.es.consequence, /no indica si se notifica/);
  assert.match(copy.ja.consequence, /通知されるかどうかはドキュメントに記載されていません/);
});

test("held create-or-reuse has reviewed copy but is not registered", () => {
  const [reuse] = heldChanges;
  assert.ok(!evidenceChanges.includes(reuse) && !extraChanges.includes(reuse));
  const copy = meetingApproval(reuse).translations;
  assert.match(copy.es.consequence, /ID externo.*sin cambios/);
  assert.match(copy.ja.consequence, /外部 ID.*変更せず/);
  assert.deepEqual(meetingField({ label: "If it exists", value: "Your existing meeting with this external ID is returned unchanged" }, "es", ""),
    { label: "Si ya existe", value: "Se devuelve sin cambios tu reunión existente con este ID externo" });
  assert.deepEqual(meetingField({ label: "Other options", value: "Not set by this request" }, "ja", ""),
    { label: "その他の会議オプション", value: "この要求では設定しません" });
});
