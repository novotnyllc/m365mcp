import assert from "node:assert/strict";
import test from "node:test";
import { oid } from "@m365mcp/broker/test/flow.mjs";
import { changes } from "@m365mcp/graph/src/changes/meetings.ts";
import { reads } from "@m365mcp/graph/src/reads/meetings.ts";
import { referencePattern } from "@m365mcp/graph/src/references.ts";
import { MailReader } from "@m365mcp/graph/src/transport.ts";
import { approvedChange } from "../src/approval-registrations.ts";
import { setup } from "./effect-fixture.mjs";

const create = "meetings.online.create", get = "meetings.online.get", find = "meetings.online.find";
const options = "meetings.online.options";
const artifacts = ["meetings.attendance.reports", "meetings.recordings.list", "meetings.transcripts.list"];
const selection = [create, get, find, options, ...artifacts];
const request = { op: create, args: {
  subject: "Budget", startDateTime: "2030-02-04T09:00:00Z", endDateTime: "2030-02-04T10:00:00Z",
} };
const meeting = {
  id: "PrivateMeeting=", ...request.args, participants: { organizer: { identity: { user: { id: oid } } }, attendees: [] },
  joinWebUrl: "https://teams.example/join", joinMeetingIdSettings: { joinMeetingId: "123456789", passcode: "hidden" },
  allowedPresenters: "everyone", allowRecording: true, recordAutomatically: false, allowTranscription: false,
};
const sensitive = /PrivateMeeting=|teams\.example|123456789|hidden/;

async function pending(t, selected = selection) {
  const state = setup(t, reads.filter(c => selection.includes(c.right.id)), changes.map(approvedChange));
  const account = await state.connect(selected);
  state.f.graph = req => Response.json(meeting, { status: req.method === "POST" ? 201 : 200 });
  const proposal = await account.propose(request);
  const page = await state.preview(proposal);
  assert.equal(state.calls.length, 0);
  return { ...state, account, page, intentId: proposal.intentId };
}

async function completed(t) {
  const state = await pending(t);
  const { f, page, account, intentId, restart } = state;
  const response = await f.consent(page);
  assert.doesNotMatch(await response.text(), /ref_|PrivateMeeting=|teams\.example/);
  state.ledger = restart();
  const receipt = await account.status(intentId);
  assert.equal(receipt.status, "Completed");
  assert.match(receipt.id, referencePattern);
  assert.doesNotMatch(JSON.stringify(receipt), sensitive);
  assert.deepEqual(await account.propose(request, intentId), receipt);
  return { ...state, args: { meetingId: receipt.id } };
}

test("a verified creation returns only a terminal meeting GET reference, expiring after ten minutes", async t => {
  let now = Date.now();
  t.mock.method(Date, "now", () => now);
  const { account, calls, args, intentId, row, sql } = await completed(t);
  const saved = sql.exec("SELECT body, expires FROM m365_cursors").one();
  assert.equal(saved.expires, now + 600_000);
  assert.doesNotMatch(JSON.stringify([row(intentId), saved]), sensitive);
  assert.equal(calls.length, 1);
  const result = await account.read(get, args);
  assert.equal(result.items[0].id, args.meetingId);
  assert.doesNotMatch(JSON.stringify(result), sensitive);
  assert.equal(calls[1].method, "GET");
  assert.equal(new URL(calls[1].url).pathname, "/v1.0/me/onlineMeetings/PrivateMeeting%3D");
  for (const op of artifacts) await assert.rejects(account.read(op, args), /invalid_arguments/);
  await assert.rejects(account.propose({ op: options, args: { ...args, allowRecording: false } }), /invalid_arguments/);
  await assert.rejects(account.read(get, { meetingId: meeting.id }), /invalid_arguments/);
  now += 600_000;
  assert.equal((await account.status(intentId)).id, undefined);
  assert.equal((await account.propose(request, intentId)).status, "Completed");
  await assert.rejects(account.read(get, args), /invalid_arguments/);
  assert.equal(calls.length, 2);
});

test("only the issuing grant and exact producer and read permissions can retrieve a creation reference", async t => {
  const { account, calls, args, intentId, ledger, connect, sql } = await completed(t);
  const { grant } = account;
  for (const patch of [
    { generation: grant.generation + 1 }, { revision: grant.revision + 1 }, { rev: "new" }, { policyVersion: "new" },
    ...[create, get, find].flatMap(id => [{ rights: grant.rights.filter(r => r.id !== id) },
      ...[{ revision: "stale" }, { limits: "x".repeat(43) }, { scopes: [] }, { effect: "send" }]
        .map(delta => ({ rights: grant.rights.map(r => r.id === id ? { ...r, ...delta } : r) }))]),
  ]) assert.equal((await ledger.status({ ...grant, ...patch }, intentId)).id, undefined);
  const other = await connect(selection);
  assert.equal((await other.status(intentId)).status, "Unavailable");
  await assert.rejects(other.read(get, args), /invalid_arguments/);
  const reduced = await connect([create, find], account.access);
  assert.equal((await reduced.status(intentId)).status, "Completed");
  assert.equal((await reduced.status(intentId)).id, undefined);
  assert.equal(sql.exec("SELECT count(*) AS n FROM m365_cursors").one().n, 0);
  assert.equal(calls.length, 1);
});

test("a create grant without the personal GET cannot issue or store a locator", async t => {
  const { account, page, f, calls, intentId, sql } = await pending(t, [create, find]);
  await f.consent(page);
  const receipt = await account.status(intentId);
  assert.equal(receipt.status, "Completed");
  assert.equal(receipt.id, undefined);
  assert.equal(sql.exec("SELECT count(*) AS n FROM m365_cursors").one().n, 0);
  assert.equal(calls.length, 1);
});

test("withdrawal after reference storage but before release purges both receipt and locator", async t => {
  const { account, page, f, intentId, calls, sql, row, connect } = await pending(t);
  const issue = MailReader.prototype.meetingResult;
  let issued;
  t.mock.method(MailReader.prototype, "meetingResult", async function(...args) {
    issued = await issue.apply(this, args);
    await f.revoke(account.access);
    return issued;
  });
  const response = await f.consent(page);
  assert.match(issued.id, referencePattern);
  assert.equal(response.status, 400);
  assert.doesNotMatch(await response.text(), /ref_|Completed|PrivateMeeting=/);
  assert.equal(row(intentId).receipt, null);
  assert.equal(row(intentId).unresolved, 1);
  assert.equal(sql.exec("SELECT count(*) AS n FROM m365_cursors").one().n, 0);
  const next = await connect(selection);
  await assert.rejects(next.read(get, { meetingId: issued.id }), /invalid_arguments/);
  assert.equal((await next.status(intentId)).status, "Unavailable");
  await assert.rejects(next.propose(request, intentId), /unavailable/);
  assert.equal(calls.length, 1);
});

test("a revoked meeting GET cannot release the provider reply or keep the reference", async t => {
  const { account, args, f, sql, calls } = await completed(t);
  const started = Promise.withResolvers(), finish = Promise.withResolvers();
  f.graph = async () => {
    started.resolve();
    await finish.promise;
    return Response.json(meeting);
  };
  const lookup = account.read(get, args);
  await started.promise;
  await f.revoke(account.access);
  finish.resolve();
  await assert.rejects(lookup);
  assert.equal(calls.length, 2);
  assert.equal(sql.exec("SELECT count(*) AS n FROM m365_cursors").one().n, 0);
});
