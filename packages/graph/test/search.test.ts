import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { rights } from "../src/mail.ts";
import { extraReads } from "../src/registry.ts";
import { search, searchOperation } from "../src/search.ts";
import { MailReader, type CursorStore, type GraphGrant } from "../src/transport.ts";

const mail = { op: "mail.search" };
const meeting = { op: "meetings.online.get", args: { meetingId: "shared" } };
const drives = { op: "files.drives.list" };
const root = "files.drive.root.children.list";
const notes = { op: "mail.notes.list" };
const denied = { op: "meetings.recordings.list", args: { meetingId: "secret" } };
const term = { query: "project", limit: 5 };
const wireMeeting = {
  id: "shared", subject: "Project", startDateTime: null, endDateTime: null, allowedPresenters: null,
  allowRecording: true, allowTranscription: true, recordAutomatically: true,
  joinWebUrl: "https://hidden.test/join", recordings: [{ contentUrl: "https://hidden.test/file" }],
};
const message = {
  id: "shared", conversationId: "hidden", subject: "Project", from: null,
  receivedDateTime: "2026-01-01T00:00:00Z", isRead: false, webLink: "https://hidden.test/mail",
  body: { content: "hidden" },
};
const note = { id: "shared", subject: "Project", lastModifiedDateTime: null };
const wireDrive = { id: "b!owner", driveType: "business", name: "Project", owner: { user: { id: "subject" } } };

function contract(op: string) {
  const read = extraReads.find(c => c.operation.op === op);
  assert.ok(read, op);
  return read;
}

function fixture(t: TestContext, respond: (request: Request) => Response | Promise<Response>) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const records = new Map<string, string>();
  let gets = 0;
  const store: CursorStore = {
    async get(_, key) {
      gets++;
      return records.get(key);
    },
    async put(_, value, expires, recheck) {
      assert.ok(expires > Date.now() && expires <= Date.now() + 600_000);
      recheck();
      const id = String(records.size + 1).padStart(30, "A");
      records.set(id, value);
      return id;
    },
  };
  const reader = new MailReader(() => store, {
    exec: (query, ...args) => db.prepare(query).all(...args),
  }, extraReads);
  const calls: Request[] = [];
  const dispatches: string[] = [];
  t.mock.method(globalThis, "fetch", (request: Request) => {
    calls.push(request);
    return respond(request);
  });
  function grant(...ops: string[]): GraphGrant {
    return {
      identity: { tid: "tenant", oid: "subject" }, clientId: "client", lineage: "lineage",
      revision: 1, generation: 1, rev: "rev", policyVersion: "policy",
      rights: ops.map(op => op === mail.op ? rights[0] : contract(op).right),
      recheck() {},
      async dispatch(id, prepare) {
        assert.ok(this.rights.some(r => r.id === id));
        dispatches.push(id);
        const start = prepare(this.lineage);
        this.recheck();
        const value = await start();
        this.recheck();
        return value;
      },
    };
  }
  function run(g: GraphGrant, args: unknown, signal?: AbortSignal) {
    return search(g, reader, extraReads, store, args, signal);
  }
  return { reader, grant, run, store, records, calls, dispatches, db, gets: () => gets };
}

test("only explicitly supported registered reads with reachable producers are discoverable", t => {
  const f = fixture(t, () => Response.json({}));
  const g = f.grant(mail.op, root, denied.op, "onenote.childGroups", "onenote.groupSections", "onenote.pages");
  const metadata = searchOperation(g, extraReads);
  assert.ok(metadata);
  assert.equal(metadata.op, "search.permitted");
  assert.equal(metadata.revision, "1");
  assert.deepEqual(metadata, searchOperation(f.grant(mail.op), []));
  assert.doesNotMatch(JSON.stringify(metadata), /files|drive|meeting|recording|onenote|secret|javascript/i);
  assert.equal(searchOperation(f.grant(root, denied.op), extraReads), undefined);
  assert.equal(searchOperation(f.grant(drives.op, root), [contract(root)]), undefined);
  const full = { ...g, rights: [...rights, ...extraReads.map(r => r.right)] };
  const all = searchOperation(full, extraReads);
  assert.ok(all);
  assert.deepEqual(all, searchOperation(full, extraReads.toReversed()));
  assert.equal(all.sources.length, 27);
  assert.equal(new Set(all.sources.map(s => s.op.split(".")[0])).size, 10);
  for (const source of all.sources) {
    if (source.op === mail.op) continue;
    const c = contract(source.op);
    const fields = JSON.parse(c.transport.projection);
    assert.ok(fields.id && fields[source.field], source.op);
    assert.equal(c.transport.method, "GET");
    if (source.mode === "scan") assert.match(c.operation.signature, /limit\?:number/);
  }
  assert.throws(() => searchOperation(g, [{ ...contract(root) }]), { code: "unavailable" });
  assert.throws(() => searchOperation(g, [contract(root), contract(root)]), { code: "unavailable" });
});

test("denied names, scopes, stale contracts and unknown sources leave no hints or I/O", async t => {
  const f = fixture(t, () => Response.json({ value: [message] }));
  const right = contract(meeting.op).right;
  const g = f.grant(mail.op);
  const clean = await f.run(g, { ...term, sources: [mail] });
  for (const change of [{ revision: "old" }, { limits: "other" }, { scopes: ["Mail.Read"] }, { effect: "write" }]) {
    const stale = { ...g, rights: [...rights, { ...right, ...change }] };
    assert.deepEqual(searchOperation(stale, extraReads), searchOperation(g, []));
    const result = await f.run(stale, { ...term, sources: [
      { ...meeting, cursor: "x".repeat(30) }, denied, { op: "unknown" }, mail,
    ] });
    assert.deepEqual(result, clean);
  }
  for (const op of [meeting.op, "unknown", denied.op, "mail.send", "graph.request", "search.permitted"]) {
    await assert.rejects(f.run(g, { ...term, sources: [{ op }] }), { code: "unavailable" });
  }
  assert.deepEqual(f.dispatches, Array(5).fill("mail.read"));
  assert.equal(f.gets(), 0);
  assert.equal(f.records.size, 0);
});

test("bounded input and protected arguments are validated across sources before dispatch", async t => {
  const f = fixture(t, () => Response.json({ value: [] }));
  const g = f.grant(mail.op, drives.op, root, meeting.op);
  const valid = { ...term, sources: [mail] };
  for (const extra of [
    { limit: 0 }, { limit: 6 }, { limit: 1.5 }, { query: "a".repeat(129) }, { query: "..." }, { query: "x OR body:y" },
    { account: "other" }, { cursor: "x".repeat(22) }, { sources: [] }, { sources: [mail, mail] },
    { sources: [mail, drives, meeting, denied, notes] },
    { sources: [{ ...mail, producer: "other" }] }, { sources: [{ ...mail, cursor: "https://hidden.test" }] },
    { sources: [mail, { op: root, args: { driveId: wireDrive.id } }] },
    { sources: [mail, { ...meeting, args: { ...meeting.args, accountId: "other" } }] },
    ...["account", "limit", "query", "producer", "url", "path", "cursor", "filter"].map(key =>
      ({ sources: [meeting, { ...mail, args: { [key]: "bad" } }] })),
  ]) await assert.rejects(f.run(g, { ...valid, ...extra }), { code: "invalid_arguments" });
  assert.equal(f.dispatches.length, 0);
  assert.equal(f.gets(), 0);
});

test("meeting and mail retain provenance and hide extra links when a protected file read times out", async t => {
  const f = fixture(t, request => {
    const url = new URL(request.url);
    if (url.pathname === "/v1.0/me/drives") return Response.json({ value: [wireDrive] });
    if (url.pathname === "/v1.0/me/messages") return Response.json({ value: [message, message] });
    if (url.pathname.endsWith("/onlineMeetings/shared")) return Response.json(wireMeeting);
    throw new DOMException("hidden provider details", "TimeoutError");
  });
  const g = f.grant(mail.op, drives.op, root, meeting.op);
  const driveId = (await f.reader.read(g, drives.op, {})).items[0]?.id;
  assert.match(String(driveId), /^ref_/);
  const result = await f.run(g, { ...term, sources: [mail, { op: root, args: { driveId } }, denied, meeting] });
  assert.deepEqual(f.dispatches, [drives.op, "mail.read", root, meeting.op]);
  assert.deepEqual(result.items.map(i => [i.id, i.op]), [["shared", mail.op], ["shared", meeting.op]]);
  assert.deepEqual(result.coverage.map(c => [c.op, c.status, c.error]),
    [[mail.op, "end", undefined], [root, "failed", "provider_error"], [meeting.op, "end", undefined]]);
  assert.equal(result.complete, false);
  assert.doesNotMatch(JSON.stringify(result), /hidden|record|secret|https:|b!owner|join|lineage/i);
  assert.equal(new URL(f.calls[1]!.url).searchParams.get("$search"), '"project"');
  assert.equal(new URL(f.calls[2]!.url).pathname, "/v1.0/drives/b!owner/root/children");
  assert.equal(f.db.prepare("SELECT SUM(requests) AS total FROM mail_quota").get()?.total, 4);
});

for (const [language, query, exact] of [
  ["en", "project", "PROJECT"], ["es", "reunión", "REUNIO\u0301N"], ["ja", "プロジェクト", "ﾌﾟﾛｼﾞｪｸﾄ"],
] as const) {
  test(language + " ranks exact, prefix, substring and native matches after filtering and deduplication", async t => {
    const f = fixture(t, request => new URL(request.url).pathname.endsWith("/messages") ?
      Response.json({ value: [
        { ...message, subject: "different" }, { ...message, id: "best", subject: "a " + query },
        { ...message, id: "best", subject: exact },
      ] }) : Response.json({ value: [
        { ...note, subject: "a " + query }, { ...note, id: "unrelated", subject: "other", extra: query },
        { ...note, id: "prefix", subject: query + "!" }, { ...note, id: "same", subject: exact },
      ] }));
    const result = await f.run(f.grant(mail.op, notes.op), { query, limit: 4, sources: [mail, notes] });
    assert.equal(result.complete, true);
    assert.deepEqual(result.items.map(i => [i.op, i.id, i.match]), [
      [mail.op, "best", "exact"], [notes.op, "same", "exact"], [notes.op, "prefix", "prefix"],
      [notes.op, "shared", "contains"], [mail.op, "shared", "native"],
    ]);
    assert.equal(result.coverage.length, 2);
    for (const call of f.calls) assert.equal(new URL(call.url).searchParams.get("$top"), "4");
  });
}
