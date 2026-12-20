import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { defineRead } from "../src/contracts.ts";
import { rights } from "../src/mail.ts";
import { extraReads } from "../src/registry.ts";
import { referenceExample, referencePattern } from "../src/references.ts";
import { search, searchCandidate, searchOperation } from "../src/search.ts";
import { mailItemKey, MailReader, type CursorStore, type GraphGrant } from "../src/transport.ts";

const mail = { op: "mail.search" };
const findMeeting = "meetings.online.find";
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
  function preview(g: GraphGrant, args: unknown, signal?: AbortSignal) {
    return searchCandidate.run(g, reader, extraReads, store, args, signal);
  }
  return { reader, grant, run, preview, store, records, calls, dispatches, db, gets: () => gets };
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
  assert.equal(all.sources.length, 66);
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

test("shared calendar permissions and SharePoint column details remain direct reads only", async t => {
  const f = fixture(t, () => assert.fail("unexpected Graph request"));
  const grant = { ...f.grant(), rights: extraReads.map(c => c.right) };
  const sources = searchOperation(grant, extraReads)?.sources;
  assert.ok(sources);
  for (const op of ["calendar.shared.calendars", "sharepoint.columns.siteColumn", "sharepoint.columns.listColumn",
    "sharepoint.columns.siteTypeColumn", "sharepoint.columns.listTypeColumn"]) {
    const c = contract(op);
    assert.equal(c.right.revision, "2");
    assert.equal(sources.some(source => source.op === op), false);
    await assert.rejects(f.run(grant, { ...term, sources: [{ op, args: c.operation.example }] }), { code: "unavailable" });
  }
  for (const suffix of ["site", "list", "siteType", "listType"]) {
    const op = "sharepoint.columns." + suffix;
    assert.equal(contract(op).right.revision, "1");
    assert.deepEqual(sources.find(s => s.op === op), { op, mode: "scan", field: "name" });
  }
  assert.equal(f.gets(), 0);
  assert.deepEqual(f.dispatches, []);
});

test("meeting search requires the current revision and the selected join ID producer", async t => {
  const f = fixture(t, () => assert.fail("unreachable meeting source"));
  const active = f.grant(findMeeting, meeting.op);
  assert.deepEqual(searchOperation(active, extraReads)?.sources.map(s => s.op), [meeting.op]);
  assert.equal(searchOperation(active, [contract(meeting.op)]), undefined);
  const old = { ...contract(meeting.op).right, revision: "1" };
  for (const grant of [f.grant(meeting.op), { ...active, rights: [contract(findMeeting).right, old] }]) {
    assert.equal(searchOperation(grant, extraReads), undefined);
    await assert.rejects(f.run(grant, { ...term, sources: [meeting] }), { code: "unavailable" });
  }
  await assert.rejects(f.run(active, { ...term, sources: [meeting] }), { code: "invalid_arguments" });
  assert.deepEqual(f.dispatches, []);
});

test("a new matching source grant and registration still require review for search", async t => {
  const f = fixture(t, () => Response.json({}));
  const future = defineRead({
    op: notes.op, topic: "mail.notes", source: "Notes", revision: "3", effect: "read",
    label: { en: "Notes", es: "Notas", ja: "メモ" }, terms: "notes", description: "Notes.", example: {},
    scope: "Mail.Read", version: "v1.0", method: "GET", target: "me", path: "/me/notes",
    operationId: "me.ListNotes", documentation: "user-list-notes", paging: "page", fields: { id: "id", subject: "string" },
    produces: { field: "id", kind: "mail.note" },
  });
  const grant = { ...f.grant(notes.op), rights: [future.right] };
  assert.equal(searchOperation(grant, [future]), undefined);
  await assert.rejects(search(grant, f.reader, [future], f.store, { ...term, sources: [notes] }), { code: "unavailable" });
  assert.equal(f.calls.length, 0);
});

function normalizeReferences(result: Awaited<ReturnType<typeof search>>) {
  return { ...result, items: result.items.map(item => {
    assert.match(item.id, referencePattern);
    return { ...item, id: "reference" };
  }) };
}

test("denied names, scopes, stale contracts and unknown sources leave no hints or I/O", async t => {
  const f = fixture(t, () => Response.json({ value: [message] }));
  const right = contract(meeting.op).right;
  const g = f.grant(mail.op);
  const clean = await f.run(g, { ...term, sources: [mail] });
  const recordsPerPage = f.records.size;
  for (const change of [{ revision: "old" }, { limits: "other" }, { scopes: ["Mail.Read"] }, { effect: "write" }]) {
    const stale = { ...g, rights: [...rights, { ...right, ...change }] };
    assert.deepEqual(searchOperation(stale, extraReads), searchOperation(g, []));
    const result = await f.run(stale, { ...term, sources: [
      { ...meeting, cursor: "x".repeat(30) }, denied, { op: "unknown" }, mail,
    ] });
    assert.deepEqual(normalizeReferences(result), { ...normalizeReferences(clean), complete: false });
  }
  for (const op of [meeting.op, "unknown", denied.op, "mail.send", "graph.request", "search.permitted"]) {
    await assert.rejects(f.run(g, { ...term, sources: [{ op }] }), { code: "unavailable" });
  }
  assert.deepEqual(f.dispatches, Array(5).fill("mail.read"));
  assert.equal(f.gets(), 0);
  assert.equal(f.records.size, recordsPerPage * f.calls.length);
});

test("mixed selections retain permitted hits and report only that coverage is incomplete", async t => {
  const f = fixture(t, () => Response.json({ value: [message] }));
  const grant = f.grant(mail.op, denied.op, root);
  const clean = await f.run(grant, { ...term, sources: [mail] });
  const recordsPerPage = f.records.size;
  assert.equal(clean.complete, true);
  assert.equal(clean.items.length, 1);
  const skipped = ["unknown", denied.op, root, notes.op, "mail.send"];
  for (const op of skipped) {
    const attempted = { op, args: { meetingId: "secret" }, cursor: "x".repeat(30) };
    const result = await f.run(grant, { ...term, sources: [attempted, mail] });
    assert.deepEqual(normalizeReferences(result), { ...normalizeReferences(clean), complete: false });
    await assert.rejects(f.run(grant, { ...term, sources: [attempted] }), { code: "unavailable" });
  }
  assert.deepEqual(f.dispatches, Array(skipped.length + 1).fill("mail.read"));
  assert.equal(f.gets(), 0);
  assert.equal(f.records.size, recordsPerPage * f.calls.length);
});

test("bounded input and protected arguments are validated across sources before dispatch", async t => {
  const f = fixture(t, () => Response.json({ value: [] }));
  const g = f.grant(mail.op, drives.op, root, findMeeting, meeting.op);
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
    if (url.pathname === "/v1.0/me/onlineMeetings") {
      return Response.json({ value: [{ ...wireMeeting, joinMeetingIdSettings: { joinMeetingId: "1234567890" } }] });
    }
    if (url.pathname.endsWith("/onlineMeetings/shared")) return Response.json(wireMeeting);
    throw new DOMException("hidden provider details", "TimeoutError");
  });
  const g = f.grant(mail.op, drives.op, root, findMeeting, meeting.op);
  const driveId = (await f.reader.read(g, drives.op, {})).items[0]?.id;
  assert.match(String(driveId), /^ref_/);
  const meetingId = (await f.reader.read(g, findMeeting, { joinMeetingId: "1234567890" })).items[0]?.id;
  assert.match(String(meetingId), /^ref_/);
  const result = await f.run(g, { ...term, sources: [
    mail, { op: root, args: { driveId } }, denied, { op: meeting.op, args: { meetingId } },
  ] });
  assert.deepEqual(f.dispatches, [drives.op, findMeeting, "mail.read", root, meeting.op]);
  assert.deepEqual(result.items.map(i => i.op), [mail.op, meeting.op]);
  assert.match(result.items[0]?.id ?? "", referencePattern);
  assert.equal(result.items[1]?.id, meetingId);
  assert.notEqual(result.items[0]?.id, meetingId);
  assert.deepEqual(result.coverage.map(c => [c.op, c.status, c.error]),
    [[mail.op, "end", undefined], [root, "failed", "provider_error"], [meeting.op, "end", undefined]]);
  assert.equal(result.complete, false);
  assert.doesNotMatch(JSON.stringify(result), /hidden|record|secret|https:|b!owner|join|lineage/i);
  assert.equal(new URL(f.calls[2]!.url).searchParams.get("$search"), '"project"');
  assert.equal(new URL(f.calls[3]!.url).pathname, "/v1.0/drives/b!owner/root/children");
  assert.equal(f.db.prepare("SELECT SUM(requests) AS total FROM mail_quota").get()?.total, 5);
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
    assert.deepEqual(result.items.map(i => [i.op, i.title, i.match]), [
      [mail.op, exact, "exact"], [notes.op, exact, "exact"], [notes.op, query + "!", "prefix"],
      [notes.op, "a " + query, "contains"], [mail.op, "different", "native"],
    ]);
    for (const item of result.items) assert.match(item.id, referencePattern);
    assert.equal(result.coverage.length, 2);
    for (const call of f.calls) assert.equal(new URL(call.url).searchParams.get("$top"), "4");
  });
}

test("per-source cursors bind the term, limit, source, generation and account even with a shared store", async t => {
  const f = fixture(t, request => {
    const url = new URL(request.url);
    const next = url.searchParams.has("$skip");
    const native = url.pathname.endsWith("/messages");
    return Response.json({
      value: [native ? message : { ...note, subject: next ? "Project" : "unrelated" }],
      ...(!next && { "@odata.nextLink": request.url + "&$skip=1" }),
    });
  });
  const grant = f.grant(mail.op, notes.op);
  const first = await f.run(grant, { ...term, sources: [mail, notes] });
  assert.deepEqual(first.items.map(i => i.op), [mail.op]);
  assert.equal(first.complete, false);
  assert.deepEqual(first.coverage.map(c => c.status), ["more", "more"]);
  const [messagePage, notePage] = first.coverage;
  assert.ok(notePage?.cursor && messagePage?.cursor);
  assert.notEqual(notePage.cursor, messagePage.cursor);
  assert.doesNotMatch(JSON.stringify(first), /https:|skip|@odata|binding/);
  const args = { ...term, sources: [{ ...notes, cursor: notePage.cursor }] };
  const invalid = [{ ...args, query: "other" }, { ...args, limit: 2 },
    { ...args, sources: [{ ...notes, cursor: messagePage.cursor }] },
    { ...args, sources: [{ ...notes, cursor: "x".repeat(30) }] }];
  const wrapped = f.records.get(notePage.cursor);
  assert.ok(wrapped);
  const opened = JSON.parse(wrapped);
  invalid.push({ ...args, sources: [{ ...notes, cursor: opened.cursor }] });
  for (const changed of invalid) {
    const result = await f.run(grant, changed);
    assert.equal(result.coverage[0]?.error, "invalid_cursor");
    assert.equal(result.complete, false);
    assert.deepEqual(result.items, []);
  }
  for (const change of [
    { identity: { ...grant.identity, tid: "other" } }, { identity: { ...grant.identity, oid: "other" } },
    { clientId: "other" }, { generation: 2 }, { revision: 2 }, { lineage: "other" },
    { rev: "new" }, { policyVersion: "new" },
  ]) {
    const result = await f.run({ ...grant, ...change }, args);
    assert.equal(result.coverage[0]?.error, "invalid_cursor");
    assert.deepEqual(result.items, []);
  }
  await assert.rejects(f.reader.read(grant, notes.op, { limit: 5 }, notePage.cursor), { code: "invalid_cursor" });
  assert.equal(f.calls.length, 2);
  const resumed = await f.run(grant, args);
  assert.equal(resumed.complete, true);
  assert.deepEqual(resumed.coverage, [{ op: notes.op, field: "subject", limit: 5, mode: "scan", continued: true, status: "end" }]);
  assert.deepEqual(resumed.items.map(i => i.op), [notes.op]);
  assert.equal(f.calls.length, 3);
  assert.equal(new URL(f.calls[2]!.url).searchParams.get("$skip"), "1");
  for (const damaged of [JSON.stringify({ ...opened, expiresAt: Date.now() - 1 }), "hidden malformed data"]) {
    f.records.set(notePage.cursor, damaged);
    const mixed = await f.run(grant, { ...term, sources: [...args.sources, { ...mail, cursor: messagePage.cursor }] });
    assert.deepEqual(mixed.coverage.map(c => c.status), ["failed", "end"]);
    assert.equal(mixed.complete, false);
    assert.doesNotMatch(JSON.stringify(mixed), /hidden/);
  }
});

test("simultaneous grants on one reader cannot mix hidden sources, hits, cursors or credentials", async t => {
  const f = fixture(t, async request => {
    const first = request.headers.get("Authorization") === "Bearer first";
    await new Promise(resolve => setTimeout(resolve, first ? 2 : 1));
    return Response.json({
      value: [{ ...(first ? message : note), subject: first ? "project A" : "project B" }],
      "@odata.nextLink": request.url + "&$skip=1",
    });
  });
  const a = { ...f.grant(mail.op), lineage: "first" };
  const b = { ...f.grant(notes.op), lineage: "second" };
  const args = { ...term, sources: [mail, notes] };
  const [one, two] = await Promise.all([f.run(a, args), f.run(b, args)]);
  assert.deepEqual(one.items.map(i => [i.op, i.title]), [[mail.op, "project A"]]);
  assert.deepEqual(two.items.map(i => [i.op, i.title]), [[notes.op, "project B"]]);
  assert.doesNotMatch(JSON.stringify(one), /mail.notes|project B|first|second/);
  assert.doesNotMatch(JSON.stringify(two), /mail.search|project A|first|second/);
  assert.deepEqual(f.calls.map(c => [c.headers.get("Authorization"), new URL(c.url).pathname]), [
    ["Bearer first", "/v1.0/me/messages"], ["Bearer second", "/v1.0/me/notes"],
  ]);
  const attempt = await f.run(b, { ...term, sources: [{ ...notes, cursor: one.coverage[0]?.cursor }] });
  assert.equal(attempt.coverage[0]?.error, "invalid_cursor");
  assert.equal(f.calls.length, 2);
});

test("revocation and cancellation prevent release and block further reads", async t => {
  const controller = new AbortController();
  let revoked = false;
  let cancel = false;
  const f = fixture(t, () => {
    if (cancel) controller.abort();
    else revoked = true;
    return Response.json({ value: [message] });
  });
  const grant = f.grant(mail.op, notes.op);
  grant.recheck = () => { if (revoked) throw Error("revoked"); };
  const args = { ...term, sources: [mail, notes] };
  await assert.rejects(f.run(grant, args), { message: "revoked" });
  assert.equal(f.calls.length, 1);
  revoked = false;
  cancel = true;
  await assert.rejects(f.run(grant, args, controller.signal), { name: "AbortError" });
  assert.equal(f.calls[1]?.signal.aborted, true);
  await assert.rejects(f.run(grant, args, controller.signal), { name: "AbortError" });
  assert.equal(f.calls.length, 2);
  assert.equal(f.records.size, 0);
});

test("a changed grant during continuation lookup blocks dispatch and release", async t => {
  const f = fixture(t, request => Response.json({ value: [note], "@odata.nextLink": request.url + "&$skip=1" }));
  const g = f.grant(notes.op);
  const result = await f.run(g, { ...term, sources: [notes] });
  const cursor = result.coverage[0]?.cursor;
  assert.ok(cursor);
  const get = f.store.get;
  f.store.get = async (lineage, id) => {
    const value = await get(lineage, id);
    g.recheck = () => { throw Error("revoked"); };
    return value;
  };
  await assert.rejects(f.run(g, { ...term, sources: [{ ...notes, cursor }] }), { message: "revoked" });
  assert.equal(f.calls.length, 1);
});

test("an oversized provider page and terminal incomplete native results cannot claim full coverage", async t => {
  const f = fixture(t, request => Response.json({ value: new URL(request.url).pathname.endsWith("/messages") ?
    [{ ...message, subject: "project" + "💡".repeat(120) }] : [note, note] }));
  const grant = f.grant(notes.op, mail.op);
  const large = await f.run(grant, { ...term, limit: 1, sources: [notes] });
  assert.equal(large.complete, false);
  assert.deepEqual(large.items, []);
  assert.equal(large.coverage[0]?.status, "failed");
  const capped = await search(grant, {
    async read(...args) { return { ...await f.reader.read(...args), complete: false }; },
  }, extraReads, f.store, { ...term, sources: [mail] });
  assert.equal(capped.complete, false);
  assert.equal(capped.coverage[0]?.status, "partial");
  assert.equal(capped.coverage[0]?.cursor, undefined);
  assert.equal(capped.items[0]?.truncated, true);
  assert.equal(capped.items[0]?.title.isWellFormed(), true);
  assert.equal(Array.from(capped.items[0]?.title ?? "").length, 96);
});

test("a protected file scan rejects remote aliases before matching or returning any links", async t => {
  const f = fixture(t, request => Response.json({ value: new URL(request.url).pathname.endsWith("/drives") ?
    [wireDrive] : [{ id: "secret", name: "project secret", remoteItem: { id: "hidden" }, size: 1,
      parentReference: { driveId: wireDrive.id }, webUrl: "https://hidden.test" }] }));
  const grant = f.grant(drives.op, root);
  const driveId = (await f.reader.read(grant, drives.op, {})).items[0]?.id;
  const args = { ...term, sources: [{ op: root, args: { driveId } }] };
  const result = await f.run(grant, args);
  assert.equal(result.coverage[0]?.error, "provider_error");
  assert.deepEqual(result.items, []);
  assert.doesNotMatch(JSON.stringify(result), /secret|hidden|https:|b!owner/);
  const other = await f.run({ ...grant, lineage: "another" }, args);
  assert.equal(other.coverage[0]?.error, "invalid_arguments");
  assert.equal(f.calls.length, 2);
});

test("Teams and Excel keep their own selected producers and use the normal guarded session", async t => {
  const op = "excel.worksheets.list";
  const team = "teams.joined";
  const channel = "teams.primaryChannel";
  const book = {
    id: "book", name: "project.xlsx", size: 1, eTag: "version", cTag: "content",
    file: { mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" },
    parentReference: { driveId: wireDrive.id, id: "folder" },
  };
  const wireTeam = { id: "00000000-0000-4000-8000-000000000001", displayName: "hidden", isArchived: false };
  const sheet = { id: "{00000000-0000-4000-8000-000000000001}", name: "project", position: 0, visibility: "Visible" };
  const f = fixture(t, request => {
    const path = new URL(request.url).pathname;
    if (path.endsWith("/joinedTeams")) return Response.json({ value: [wireTeam] });
    if (path.endsWith("/primaryChannel")) return Response.json({
      id: "19:primary@thread.tacv2", displayName: "Project channel", membershipType: "standard", webUrl: "hidden",
    });
    if (path.endsWith("/drives")) return Response.json({ value: [wireDrive] });
    if (path.endsWith("/children")) return Response.json({ value: [book] });
    if (path.endsWith("/book")) return Response.json(book);
    if (path.endsWith("/createSession")) return Response.json({ id: "hidden-session", persistChanges: false }, { status: 201 });
    if (path.endsWith("/closeSession")) return new Response(null, { status: 204 });
    if (path.endsWith("/worksheets")) return Response.json({ value: [{ ...sheet, formulas: "hidden" }] });
    throw Error("unexpected read");
  });
  const grant = f.grant(op, root, drives.op, team, channel);
  const driveId = (await f.reader.read(grant, drives.op, {})).items[0]?.id;
  const driveItemId = (await f.reader.read(grant, root, { driveId })).items[0]?.id;
  const teamId = (await f.reader.read(grant, team, {})).items[0]?.id;
  const args = { ...term, limit: 1, sources: [{ op, args: { driveId, driveItemId } }, { op: channel, args: { teamId } }] };
  for (const stale of [f.grant(op, team), f.grant(op, root), f.grant(op, drives.op, channel)]) {
    await assert.rejects(f.run(stale, args), { code: "unavailable" });
  }
  assert.equal(f.calls.length, 3);
  const result = await f.run(grant, args);
  assert.deepEqual(result.items.map(i => [i.op, i.title]), [[op, "project"], [channel, "Project channel"]]);
  assert.equal(result.items.every(i => i.id.startsWith("ref_")), true);
  assert.doesNotMatch(JSON.stringify(result), /hidden|thread|b!owner|session|formulas/);
  assert.equal(result.complete, false);
  assert.deepEqual(result.coverage.map(c => c.status), ["partial", "end"]);
  assert.deepEqual(f.dispatches, [drives.op, root, team, ...Array(5).fill(op), channel]);
  assert.deepEqual(await f.calls[4]?.json(), { persistChanges: false });
});

function paged(t: TestContext, during: (url: URL) => void = () => {}) {
  t.mock.timers.enable({ apis: ["Date"], now: 1_800_000_000_000 });
  const f = fixture(t, request => {
    const url = new URL(request.url);
    during(url);
    if (url.pathname.endsWith("/messages")) return Response.json({ value: [message] });
    const skip = Number(url.searchParams.get("$skip")) + 1;
    url.searchParams.set("$skip", String(skip));
    return Response.json({ value: [{ ...note, subject: "project secret" }], "@odata.nextLink": url.href });
  });
  const grant = f.grant(notes.op, mail.op);
  async function first() {
    const page = await f.run(grant, { ...term, sources: [notes] });
    const cursor = page.coverage[0]?.cursor;
    assert.ok(cursor);
    const wrapper = f.records.get(cursor);
    assert.ok(wrapper);
    return { cursor, wrapper: JSON.parse(wrapper), source: { ...notes, cursor } };
  }
  return { ...f, grant, first };
}

test("a search continuation never extends either incoming deadline when issuing a successor", async t => {
  const f = paged(t);
  for (const shorter of ["outer", "inner"]) {
    const { cursor, wrapper, source } = await f.first();
    const key = shorter === "outer" ? cursor : wrapper.cursor;
    const record = f.records.get(key);
    assert.ok(record);
    const deadline = Date.now() + 500;
    f.records.set(key, JSON.stringify({ ...JSON.parse(record), expiresAt: deadline }));
    t.mock.timers.tick(499);
    const next = await f.run(f.grant, { ...term, sources: [source] });
    const successor = next.coverage[0]?.cursor;
    assert.ok(successor);
    const stored = f.records.get(successor);
    assert.ok(stored);
    assert.equal(JSON.parse(stored).expiresAt, deadline);
    t.mock.timers.tick(1);
    const count = f.calls.length;
    const expired = await f.run(f.grant, { ...term, sources: [{ ...notes, cursor: successor }] });
    assert.equal(expired.coverage[0]?.error, "invalid_cursor");
    assert.equal(expired.complete, false);
    assert.equal(f.calls.length, count);
  }
});

for (const stage of ["renewal", "start", "fetch", "commit", "return", "sibling"] as const) {
  test("outer search expiry at " + stage + " suppresses stale rows and continuations", async t => {
    let recordsBeforeSibling = 0;
    const f = paged(t, url => {
      if (url.pathname.endsWith("/messages")) recordsBeforeSibling = f.records.size;
      if (stage === "fetch" && url.searchParams.has("$skip") ||
          stage === "sibling" && url.pathname.endsWith("/messages")) t.mock.timers.tick(1);
    });
    const { cursor, wrapper, source } = await f.first();
    const before = f.records.size;
    f.records.set(cursor, JSON.stringify({ ...wrapper, expiresAt: Date.now() + 1 }));
    const put = f.store.put;
    f.store.put = async (lineage, data, expires, verify) => {
      const outer = JSON.parse(data).type === "search-v1";
      if (outer && stage === "commit") {
        t.mock.timers.tick(1);
        verify();
        assert.fail("expired before commit");
      }
      const token = await put(lineage, data, expires, verify);
      if (outer && stage === "return") t.mock.timers.tick(1);
      return token;
    };
    if (stage === "renewal" || stage === "start") f.grant.dispatch = async (id, prepare) => {
      if (stage === "renewal" && id === notes.op) t.mock.timers.tick(1);
      const start = prepare("synthetic");
      if (stage === "start" && id === notes.op) t.mock.timers.tick(1);
      return start();
    };
    const result = await f.run(f.grant, { ...term, sources: [source, mail] });
    assert.deepEqual(result.items.map(i => i.op), [mail.op]);
    assert.equal(result.complete, false);
    assert.equal(result.coverage[0]?.status, "failed");
    assert.equal(result.coverage[0]?.error, "invalid_cursor");
    assert.equal(result.coverage[0]?.cursor, undefined);
    assert.equal(result.coverage[1]?.status, "end");
    assert.doesNotMatch(JSON.stringify(result), /secret/);
    const beforeFetch = stage === "renewal" || stage === "start";
    assert.equal(f.calls.length, beforeFetch ? 2 : 3);
    if (beforeFetch || stage === "fetch") assert.equal(recordsBeforeSibling, before);
  });
}

test("a resumed drive scan cannot issue longer-lived resource references or nested cursors", async t => {
  t.mock.timers.enable({ apis: ["Date"], now: 1_800_000_000_000 });
  const f = fixture(t, request => {
    const url = new URL(request.url);
    url.searchParams.set("$skip", String(Number(url.searchParams.get("$skip")) + 1));
    return Response.json({ value: [wireDrive], "@odata.nextLink": url.href });
  });
  const grant = f.grant(drives.op, root);
  const first = await f.run(grant, { ...term, sources: [drives] });
  const cursor = first.coverage[0]?.cursor;
  assert.ok(cursor);
  function record(key: string) {
    const raw = f.records.get(key);
    assert.ok(raw);
    return JSON.parse(raw);
  }
  const expiresAt = Date.now() + 2;
  f.records.set(cursor, JSON.stringify({ ...record(cursor), expiresAt }));
  const page = await f.run(grant, { ...term, sources: [{ ...drives, cursor }] });
  const successor = page.coverage[0]?.cursor;
  const driveId = page.items[0]?.id;
  const resource = driveId && referencePattern.exec(driveId)?.[1];
  assert.ok(resource && successor);
  for (const key of [successor, record(successor).cursor, resource]) assert.equal(record(key).expiresAt, expiresAt);
  t.mock.timers.tick(2);
  await assert.rejects(f.reader.read(grant, root, { driveId }), { code: "invalid_arguments" });
  assert.equal(f.calls.length, 2);
});

test("note search requires the protected list and leaves detail access separately gated", async t => {
  const detail = "mail.notes.get";
  const f = fixture(t, request => new URL(request.url).pathname.endsWith("/notes") ?
    Response.json({ value: [{ ...note, id: "hiddenId", categories: ["private"] }] }) :
    Response.json({ ...note, id: "hiddenId", createdDateTime: null, categories: ["private"], hasAttachments: false }));
  const grant = f.grant(notes.op);
  const old = { ...grant, rights: [{ ...contract(notes.op).right, revision: "1" }] };
  const args = { ...term, sources: [notes] };
  assert.equal(searchOperation(old, extraReads), undefined);
  await assert.rejects(f.run(old, args), { code: "unavailable" });
  const result = await f.run(grant, args);
  assert.doesNotMatch(JSON.stringify(result), /hiddenId|private|categories/);
  const noteId = result.items[0]?.id;
  assert.ok(noteId && referencePattern.test(noteId));
  await assert.rejects(f.reader.read(grant, detail, { noteId }), { code: "unavailable" });
  const selected = f.grant(notes.op, detail);
  await assert.rejects(f.reader.read(selected, detail, { noteId: "hiddenId" }), { code: "invalid_arguments" });
  await assert.rejects(f.reader.read({ ...selected, lineage: "other" }, detail, { noteId }), { code: "invalid_arguments" });
  const page = await f.reader.read(selected, detail, { noteId });
  assert.deepEqual(page.items[0]?.categories, ["private"]);
  assert.deepEqual(f.dispatches, [notes.op, detail]);
  assert.equal(new URL(f.calls[1]!.url).pathname, "/v1.0/me/notes/hiddenId");
});

test("every reviewed source accepts its published arguments and requires its own exact read", async t => {
  const f = fixture(t, () => Response.json({ value: [message] }));
  const all = [...rights, ...extraReads.map(c => c.right)];
  const grant = { ...f.grant(), rights: all };
  const operation = searchOperation(grant, extraReads);
  assert.ok(operation);
  for (const { op, mode, field } of operation.sources) {
    const source = op === mail.op ? undefined : contract(op);
    const right = source?.right ?? rights[0];
    const { limit: _limit, ...args } = source?.operation.example ?? {};
    const input = { ...term, sources: [{ op, args }] };
    const calls: string[] = [];
    const reader = {
      async read(_grant: GraphGrant, name: string, raw: unknown) {
        calls.push(name);
        assert.deepEqual(raw, mode === "single" ? args : mode === "native" ? term : { ...args, limit: term.limit });
        if (mode === "native") return f.reader.read(_grant, name, raw);
        return { items: [{ id: "synthetic", [field]: "project", extra: "secret" }], complete: true };
      },
    };
    const page = await search(grant, reader, extraReads, f.store, input);
    assert.equal(page.items[0]?.op, op);
    assert.doesNotMatch(JSON.stringify(page), /secret/);
    const others = all.filter(r => r.id !== right.id);
    for (const replacement of [[], [{ ...right, scopes: [...right.scopes, "Mail.Send"] }],
      [{ ...right, mode: "program" }], [{ ...right, revision: "old" }], [{ ...right, limits: "other" }]]) {
      const altered = { ...grant, rights: [...others, ...replacement] };
      await assert.rejects(search(altered, reader, extraReads, f.store, input), { code: "unavailable" }, op);
    }
    assert.deepEqual(calls, [op]);
  }
  assert.equal(f.gets(), 0);
  assert.deepEqual(f.dispatches, ["mail.read"]);
});

test("shared notebook names require their own read and an independently verified shared role", async t => {
  const owned = "onenote.notebooks";
  const shared = "onenote.sharedNotebooks";
  let wrongRole = false;
  const f = fixture(t, request => {
    const isShared = new URL(request.url).searchParams.get("$filter")?.includes("Reader");
    return Response.json({ value: [{
      id: "PrivateId", displayName: wrongRole ? "Project secret" : isShared ? "Project shared" : "Project owned",
      userRole: isShared && !wrongRole ? "Reader" : "Owner", isShared: true, isDefault: false, links: "secret",
    }] });
  });
  const args = { ...term, sources: [{ op: shared }, { op: owned }] };
  for (const [op, title, denied] of [[owned, "Project owned", shared], [shared, "Project shared", owned]] as const) {
    const grant = f.grant(op);
    assert.deepEqual(searchOperation(grant, extraReads)?.sources.map(s => s.op), [op]);
    const page = await f.run(grant, args);
    assert.equal(page.complete, false);
    assert.deepEqual(page.items.map(i => [i.op, i.title]), [[op, title]]);
    assert.equal(JSON.stringify(page).includes(denied), false);
    assert.doesNotMatch(JSON.stringify(page), /PrivateId|secret/);
  }
  wrongRole = true;
  const rejected = await f.run(f.grant(shared), { ...term, sources: [{ op: shared }] });
  assert.deepEqual(rejected.items, []);
  assert.equal(rejected.coverage[0]?.error, "provider_error");
  assert.doesNotMatch(JSON.stringify(rejected), /secret|PrivateId/);
  assert.deepEqual(f.dispatches, [owned, shared, shared]);
});

test("native mail uses only current opaque message references and deduplicates by private item identity", async t => {
  const messages = [
    { ...message, id: "privateA", subject: "Earlier project" },
    { ...message, id: "privateA", subject: "Project" },
    { ...message, id: "privateB", subject: "Project" },
  ];
  const f = fixture(t, request => {
    const path = new URL(request.url).pathname;
    if (path.endsWith("/messages")) return Response.json({ value: messages });
    if (path.endsWith("/messages/privateA")) return Response.json({
      ...messages[1], body: { contentType: "text", content: "permitted detail" },
    });
    return Response.json({ error: "unexpected" });
  });
  const grant = f.grant(mail.op);
  const old = { ...grant, rights: [{ ...rights[0], revision: "1" }] };
  const input = { ...term, sources: [mail] };
  assert.equal(searchOperation(old, extraReads), undefined);
  await assert.rejects(f.run(old, input), { code: "unavailable" });
  await assert.rejects(f.run(grant, { ...term, sources: [{ ...mail, args: { id: "privateA" } }] }),
    { code: "invalid_arguments" });
  assert.deepEqual(f.calls, []);

  const page = await f.reader.read(grant, mail.op, term);
  const [first, best, other] = page.items;
  assert.ok(first && best && other);
  assert.notEqual(first.id, best.id);
  const key = mailItemKey(first);
  assert.ok(key);
  assert.equal(mailItemKey(best), key);
  assert.notEqual(mailItemKey(other), key);
  const result = await search(grant, { async read() { return page; } }, extraReads, f.store, input);
  assert.deepEqual(result.items.map(hit => hit.id), [best.id, other.id]);
  for (const hit of result.items) assert.match(hit.id, referencePattern);
  assert.equal(JSON.stringify(result).includes(key), false);
  assert.doesNotMatch(JSON.stringify(result), /privateA|privateB|conversationId|hidden|Earlier/);
  const id = result.items[0]?.id;
  await assert.rejects(f.reader.read(grant, "mail.get", { id: "privateA" }), { code: "invalid_arguments" });
  await assert.rejects(f.reader.read({ ...grant, lineage: "other" }, "mail.get", { id }), { code: "invalid_arguments" });
  assert.equal(f.calls.length, 1);
  const detail = await f.reader.read(grant, "mail.get", { id });
  assert.equal(detail.items[0]?.body, "permitted detail");
  assert.equal(f.calls.length, 2);
});

test("raw or unissued native mail hits cannot appear in a search result", async t => {
  const f = fixture(t, () => assert.fail("unexpected Graph request"));
  const grant = f.grant(mail.op);
  for (const id of ["privateMessage", referenceExample]) {
    const page = await search(grant, {
      async read() { return { items: [{ id, subject: "Project hidden" }], complete: true }; },
    }, extraReads, f.store, { ...term, sources: [mail] });
    assert.deepEqual(page.items, []);
    assert.equal(page.complete, false);
    assert.equal(page.coverage[0]?.error, "provider_error");
    assert.doesNotMatch(JSON.stringify(page), /privateMessage|hidden|ref_/);
  }
});

test("an exact root lookup alone cannot search worksheets or list a folder", async t => {
  const f = fixture(t, () => assert.fail("unexpected Graph request"));
  const op = "excel.worksheets.list";
  const file = "files.drive.root.byName.get";
  const selected = [drives.op, "files.drive.root.get", file];
  for (const grant of [f.grant(...selected), f.grant(...selected, op)]) {
    assert.deepEqual(searchOperation(grant, extraReads)?.sources.map(s => s.op), [drives.op]);
    for (const target of [op, file, root]) {
      await assert.rejects(f.run(grant, { ...term, sources: [{ op: target, args: contract(target).operation.example }] }),
        { code: "unavailable" });
    }
  }
  const sources = searchOperation(f.grant(...selected, root, op), extraReads)?.sources;
  assert.deepEqual(sources?.filter(s => s.op.startsWith("excel.")), [{ op, mode: "scan", field: "name" }]);
  assert.equal(f.gets(), 0);
  assert.deepEqual(f.dispatches, []);
});

const driveSearch = "files.drive.root.search";
const siteSearch = "sharepoint.sites.search";
const groupPages = "onenote.groups.pages";
const sitePages = "onenote.sites.pages";
const myPages = "onenote.me.pages";
const memberships = "mail.groups.memberships";
const checkSite = "sharepoint.sites.get";
const tid = "11111111-1111-4111-8111-111111111111";
const collection = "33333333-3333-4333-8333-333333333333";
const web = "44444444-4444-4444-8444-444444444444";
const site = {
  id: "example.sharepoint.com," + collection + "," + web, displayName: "Project", isPersonalSite: false,
  sharepointIds: { tenantId: tid, siteId: collection, webId: web }, webUrl: "hidden",
};
const file = { id: "hidden", name: "Report", parentReference: { driveId: wireDrive.id, id: "hidden" },
  file: { mimeType: "text/plain" }, size: 5, folder: null, content: "hidden" };

test("offline candidates leave the pinned release selection, authority and descriptions separate", async t => {
  const f = fixture(t, () => assert.fail("unexpected request"));
  const added = [driveSearch, siteSearch, groupPages, sitePages, myPages];
  const all = [...rights, ...extraReads.map(r => r.right)];
  const grant = { ...f.grant(), rights: all };
  const operation = searchCandidate.operation(grant, extraReads);
  const active = searchOperation(grant, extraReads);
  assert.ok(operation?.candidate && active);
  assert.equal(Object.hasOwn(active, "candidate"), false);
  assert.equal(Object.hasOwn(operation, "js"), false);
  assert.deepEqual(operation.sources, [...active.sources,
    { op: driveSearch, mode: "native", field: "name" },
    { op: siteSearch, mode: "native", field: "displayName" },
    ...[groupPages, sitePages, myPages].map(op => ({ op, mode: "scan", field: "title" }))]);
  assert.match(operation.result, /id\?:string/);
  assert.match(operation.description, /match beyond names/);
  assert.doesNotMatch(active.description, /drive search|site search|accessible page titles/i);
  for (const op of added) {
    const right = contract(op).right;
    assert.equal(right.revision, "1");
    const input = { ...term, sources: [{ op }] };
    await assert.rejects(f.run(grant, input), { code: "unavailable" });
    await assert.rejects(f.run(grant, { ...input, candidate: true }), { code: "invalid_arguments" });
    const others = all.filter(r => r.id !== op);
    for (const replacement of [[], [{ ...right, revision: "2" }], [{ ...right, limits: "different" }],
      [{ ...right, mode: "program" }], [{ ...right, scopes: [...right.scopes, "Mail.Read"] }]]) {
      const stale = { ...grant, rights: [...others, ...replacement] };
      assert.equal(searchCandidate.operation(stale, extraReads)?.sources.some(s => s.op === op), false);
      await assert.rejects(f.preview(stale, input), { code: "unavailable" });
    }
    await assert.rejects(searchCandidate.run(grant, f.reader, extraReads.filter(r => r.right.id !== op), f.store, input),
      { code: "unavailable" });
  }
  const mailOnly = f.grant(mail.op, driveSearch, groupPages, sitePages);
  assert.deepEqual(searchCandidate.operation(mailOnly, extraReads), { ...searchOperation(mailOnly, extraReads), candidate: true });
  const siteOnly = searchCandidate.operation(f.grant(siteSearch), extraReads);
  assert.ok(siteOnly);
  assert.deepEqual(siteOnly.example.sources, [{ op: siteSearch, args: {} }]);
  assert.doesNotMatch(JSON.stringify(siteOnly), /drive|mail|notebook|page titles|\.sites\.get|javascript/i);
  assert.equal(f.calls.length + f.gets(), 0);
});

test("candidate native terms and targets are validated for every selected source before dispatch", async t => {
  const f = fixture(t, () => assert.fail("invalid input dispatched"));
  const grant = f.grant(drives.op, driveSearch, siteSearch, mail.op);
  for (const [op, query, args] of [
    [driveSearch, "report", { driveId: wireDrive.id }],
    [driveSearch, "report", { driveId: referenceExample, q: "other" }],
    [driveSearch, "report", { driveId: referenceExample, account: "other" }],
    [driveSearch, "user@example", { driveId: referenceExample }],
    [driveSearch, " report ", { driveId: referenceExample }],
    [siteSearch, "report", { query: "other" }], [siteSearch, "report", { tenant: "other" }],
    [siteSearch, "x", {}], [siteSearch, "report OR all", {}], [siteSearch, "a".repeat(81), {}],
  ]) {
    await assert.rejects(f.preview(grant, { ...term, query, sources: [mail, { op, args }] }), { code: "invalid_arguments" });
  }
  assert.equal(f.calls.length + f.gets(), 0);
});

test("native drive pages preserve same-name hits and bind each cursor to its source, term, target and account", async t => {
  const f = fixture(t, request => {
    const url = new URL(request.url);
    if (url.pathname.endsWith("/drives")) return Response.json({ value: [wireDrive] });
    assert.equal(url.pathname, "/v1.0/drives/b!owner/root/search(q='proyecto%20%E6%9D%B1%E4%BA%AC')");
    assert.equal(url.searchParams.get("$top"), "2");
    return Response.json(url.searchParams.has("$skipToken") ? { value: [{ ...file, name: "Proyecto 東京" }] } :
      { value: [file, { ...file, id: "hidden2", parentReference: { ...file.parentReference, id: "elsewhere" } }],
        "@odata.nextLink": request.url + "&$skipToken=hidden" });
  });
  const g = f.grant(drives.op, driveSearch, siteSearch);
  const driveId = (await f.reader.read(g, drives.op, {})).items[0]?.id;
  const source = { op: driveSearch, args: { driveId } };
  const input = { query: "proyecto 東京", limit: 2, sources: [source] };
  const first = await f.preview(g, input);
  assert.deepEqual(first.items, Array(2).fill({ op: driveSearch, title: "Report", match: "native", truncated: false }));
  assert.equal(first.complete, false);
  assert.equal(first.coverage[0]?.status, "more");
  assert.doesNotMatch(JSON.stringify(first), /hidden|owner|elsewhere|text\/plain|size|parentReference/);
  const cursor = first.coverage[0]?.cursor;
  assert.ok(cursor);
  const next = { ...input, sources: [{ ...source, cursor }] };
  for (const args of [{ ...next, query: "different" }, { ...next, limit: 1 },
    { ...next, sources: [{ op: siteSearch, cursor }] },
    { ...next, sources: [{ op: driveSearch, args: { driveId: referenceExample }, cursor }] }]) {
    assert.equal((await f.preview(g, args)).coverage[0]?.error, "invalid_cursor");
  }
  for (const sibling of [{ ...g, identity: { ...g.identity, oid: "sibling" } }, { ...g, lineage: "sibling" }]) {
    assert.equal((await f.preview(sibling, next)).coverage[0]?.error, "invalid_cursor");
    assert.equal((await f.preview(sibling, input)).coverage[0]?.error, "invalid_arguments");
  }
  assert.equal(f.calls.length, 2);
  const last = await f.preview(g, next);
  assert.equal(last.complete, true);
  assert.equal(last.coverage[0]?.continued, true);
  assert.deepEqual(last.items, [{ op: driveSearch, title: "Proyecto 東京", match: "exact", truncated: false }]);
  assert.deepEqual(f.dispatches, [drives.op, driveSearch, driveSearch]);
});

test("a failing tenant or drive check cannot influence a permitted sibling or reveal omitted sources", async t => {
  let wrongSite = false;
  const f = fixture(t, request => {
    const url = new URL(request.url);
    if (url.pathname.endsWith("/drives")) return Response.json({ value: [wireDrive] });
    if (url.pathname === "/v1.0/sites") {
      assert.equal(url.searchParams.get("search"), term.query);
      assert.equal(url.searchParams.get("$top"), "5");
      return Response.json({ value: [wrongSite ? { ...site, displayName: "hidden", sharepointIds: {
        ...site.sharepointIds, tenantId: web } } : site] });
    }
    if (url.pathname.startsWith("/v1.0/sites/")) return Response.json(site);
    return Response.json({ value: [{ ...file, name: "Project hidden", parentReference: { driveId: "b!other", id: "hidden" } }] });
  });
  const g = { ...f.grant(drives.op, driveSearch, siteSearch, checkSite), identity: { tid, oid: "subject" } };
  const driveId = (await f.reader.read(g, drives.op, {})).items[0]?.id;
  const args = { ...term, sources: [{ op: driveSearch, args: { driveId } }, { op: siteSearch }, { op: myPages }] };
  const page = await f.preview(g, args);
  assert.deepEqual(page.coverage.map(c => [c.op, c.status]), [[driveSearch, "failed"], [siteSearch, "end"]]);
  assert.equal(page.complete, false);
  assert.equal(page.items.length, 1);
  const siteId = page.items[0]?.id;
  assert.match(siteId ?? "", referencePattern);
  assert.doesNotMatch(JSON.stringify(page), /hidden|other|sharepoint\.com|onenote|tenant|driveId/);
  await assert.rejects(f.reader.read({ ...g, identity: { tid, oid: "sibling" } }, checkSite, { siteId }));
  assert.equal(f.calls.length, 3);
  const verified = await f.reader.read(g, checkSite, { siteId });
  assert.match(String(verified.items[0]?.id), referencePattern);
  wrongSite = true;
  const result = await f.preview(g, { ...term, sources: [{ op: siteSearch }, drives] });
  assert.deepEqual(result.coverage.map(c => c.status), ["failed", "end"]);
  assert.deepEqual(result.items.map(i => i.op), [drives.op]);
  assert.equal(result.complete, false);
  assert.doesNotMatch(JSON.stringify(result), /hidden|sharepoint\.com|tenantId/);
});

test("one-page title scans preserve each location's owner, parent and before/after checks", async t => {
  const members = { value: [{ id: collection, displayName: "Team", "@odata.type": "#microsoft.graph.group", groupTypes: ["Unified"] }] };
  const row = {
    id: "hiddenPage", title: "Project", content: "hidden", lastModifiedDateTime: "2026-07-10T14:00:00Z",
    parentNotebook: { id: "hiddenBook", displayName: "Hidden", isShared: true, userRole: "Reader" },
    parentSection: { id: "hiddenSection", displayName: "Hidden" },
  };
  const titles = { value: [row, { ...row, id: "other", title: "Unrelated", content: "Project" }] };
  const replies: object[] = [members, { value: [site] }, site];
  const f = fixture(t, request => {
    const url = new URL(request.url);
    assert.equal(request.method, "GET");
    if (url.pathname.endsWith("/onenote/pages")) {
      assert.equal(url.searchParams.get("$top"), "2");
      assert.equal(url.searchParams.has("$search"), false);
    }
    const result = replies.shift();
    assert.ok(result);
    return Response.json(result);
  });
  const g = { ...f.grant(memberships, groupPages, siteSearch, checkSite, sitePages, myPages), identity: { tid, oid: web } };
  const groupId = (await f.reader.read(g, memberships, {})).items[0]?.id;
  const unchecked = (await f.preview(g, { ...term, sources: [{ op: siteSearch }] })).items[0]?.id;
  const siteId = (await f.reader.read(g, checkSite, { siteId: unchecked })).items[0]?.id;
  const groups = { op: groupPages, args: { groupId } };
  const sites = { op: sitePages, args: { siteId } };
  const input = { ...term, limit: 2, sources: [groups, sites, { op: myPages }] };
  for (const source of [groups, sites]) {
    const sibling = { ...g, identity: { tid, oid: collection } };
    const page = await f.preview(sibling, { ...term, sources: [source] });
    assert.equal(page.coverage[0]?.error, "invalid_arguments");
  }
  const wrong = await f.preview(g, { ...term, sources: [{ op: sitePages, args: { siteId: unchecked } }] });
  assert.equal(wrong.coverage[0]?.error, "invalid_arguments");
  assert.equal(f.calls.length, 3);
  replies.push(members, titles, members, site, titles, site, titles);
  const page = await f.preview(g, input);
  assert.equal(page.complete, true);
  assert.deepEqual(page.items.map(hit => [hit.op, hit.title, hit.match]),
    [groupPages, sitePages, myPages].map(op => [op, "Project", "exact"]));
  assert.deepEqual(f.dispatches.slice(3), [memberships, groupPages, memberships, checkSite, sitePages, checkSite, myPages]);
  assert.match(page.items[0]?.id ?? "", referencePattern);
  assert.match(page.items[1]?.id ?? "", referencePattern);
  assert.equal(Object.hasOwn(page.items[2]!, "id"), false);
  assert.doesNotMatch(JSON.stringify(page), /hidden|parentNotebook|sharepoint\.com|unrelated|userRole/i);
  replies.push(members, titles, { value: [] }, site, titles, { ...site, isPersonalSite: true }, titles);
  const revoked = await f.preview(g, input);
  assert.equal(revoked.complete, false);
  assert.deepEqual(revoked.coverage.map(c => c.status), ["failed", "failed", "end"]);
  assert.deepEqual(revoked.items, page.items.slice(2));
  assert.equal(replies.length, 0);
});

test("candidate and release continuations are disjoint, including when both use the same typed read", async t => {
  const f = fixture(t, request => Response.json({ value: [wireDrive], "@odata.nextLink": request.url + "&$skip=1" }));
  const g = f.grant(drives.op);
  const input = { ...term, sources: [drives] };
  for (const [start, other] of [[f.run, f.preview], [f.preview, f.run]] as const) {
    const cursor = (await start(g, input)).coverage[0]?.cursor;
    assert.ok(cursor);
    const result = await other(g, { ...term, sources: [{ ...drives, cursor }] });
    assert.equal(result.coverage[0]?.error, "invalid_cursor");
    assert.equal(result.complete, false);
    assert.deepEqual(result.items, []);
  }
  assert.equal(f.calls.length, 2);
});

test("hidden candidate terms, invalid inputs and cursors never affect a permitted sibling", async t => {
  const f = fixture(t, () => Response.json({ value: [site] }));
  const g = { ...f.grant(siteSearch), identity: { tid, oid: "subject" } };
  for (const op of [driveSearch, groupPages, "unknown", "mail.send"]) {
    const hidden = { op, args: { q: "hidden", driveId: "hidden" }, cursor: "x".repeat(30) };
    const result = await f.preview(g, { ...term, sources: [hidden, { op: siteSearch }] });
    assert.equal(result.complete, false);
    assert.deepEqual(result.coverage, [{ op: siteSearch, mode: "native", field: "displayName", continued: false, limit: 5, status: "end" }]);
    assert.deepEqual(result.items.map(i => i.op), [siteSearch]);
    assert.doesNotMatch(JSON.stringify(result), /drive|group|unknown|hidden|mail/i);
    await assert.rejects(f.preview(g, { ...term, sources: [hidden] }), { code: "unavailable" });
  }
  assert.equal(f.gets(), 0);
  assert.deepEqual(f.dispatches, Array(4).fill(siteSearch));
});
