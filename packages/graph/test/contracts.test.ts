import { mailDeltaSpecs } from "../src/mail-delta.ts";
import { taskFields } from "../src/task-data.ts";
import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { defineRead, type ReadSpec, type ReadContract } from "../src/contracts.ts";
import { identifiers } from "../src/projection.ts";
import { issueReferences } from "../src/references.ts";
import { extraReads } from "../src/registry.ts";
import { rights } from "../src/mail.ts";
import { MailReader, pageExpiry, type GraphGrant } from "../src/transport.ts";

const args = { listId: "A=", title: "Pat's list & others" };
const produces = { field: "id", kind: "fixture.row" };
const template = {
  op: "fixture.list", topic: "fixture.rows", source: "Fixture", revision: "1", effect: "read",
  label: { en: "List", es: "Lista", ja: "一覧" }, terms: "rows", description: "List rows.", example: args,
  scope: "Fixture.Read", version: "beta", method: "GET", target: "me", path: "/me/lists/{list-id}/rows",
  operationId: "fixture.List", documentation: "fixture-list", paging: "page",
  fields: { title: "string", metadata: { nullable: { name: "string" } }, values: [{ n: "number", ok: "boolean" }] },
  args: { listId: "id", title: "text" }, ids: { "list-id": "listId" }, filter: { field: "title", op: "eq", arg: "title" },
} as const satisfies ReadSpec;
const issuer = defineRead({ ...template, op: "fixture.issuer", fields: { id: "id" }, args: {}, ids: {}, filter: undefined, example: {},
  path: "/me/selection", produces: { field: "id", kind: "fixture.selected" } });
const selected = { kind: "fixture.selected", from: [issuer.operation.op] };
const list = { ...template, consumes: { listId: selected } };
const search = {
  op: "fixture.find", topic: list.topic, source: list.source, revision: "1", effect: "read",
  label: list.label, terms: "find", description: "Find matches.", example: { term: "a" },
  scope: list.scope, version: "v1.0", method: "POST", target: "me", path: "/me/find",
  operationId: "fixture.Find", documentation: "fixture-find", paging: "single", fields: { count: "number" },
  args: { term: "text" }, body: { searchText: "term" }, sideEffectFree: "This fixture only counts matches.",
} as const satisfies ReadSpec;
const cursor = "abcdefghijklmnopqrstuvwxyz";
const row = { title: args.title, metadata: { name: "N" }, values: [{ n: 1, ok: true }] };

function fixture(t: TestContext, contract: ReadContract, respond: (request: Request) => Response) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const sql = { exec(query: string, ...params: (string | number)[]) { return db.prepare(query).all(...params); } };
  const calls: Request[] = [];
  let record: string | undefined;
  const records = new Map<string, string>();
  const store = {
    async get(_: string, key: string) { return key === cursor ? record : records.get(key); },
    async put(_: string, value: string) { record = value; return cursor; },
  };
  const grant: GraphGrant = {
    identity: { tid: "tenant", oid: "subject" }, clientId: "app", lineage: "first",
    generation: 1, revision: 1, rev: "current", policyVersion: "v1", rights: [contract.right, issuer.right],
    recheck() {},
    async dispatch(id, prepare) {
      assert.equal(id, contract.operation.op);
      const start = prepare("synthetic");
      this.recheck();
      const before = calls.length;
      const pending = start();
      assert.equal(calls.length, before + 1);
      const result = await pending;
      this.recheck();
      return result;
    },
  };
  t.mock.method(globalThis, "fetch", async (request: Request) => { calls.push(request); return respond(request); });
  const open = (reads?: readonly ReadContract[]) => new MailReader(() => store, sql, reads);
  async function protect(raw: Record<string, unknown>) {
    const input = { ...raw };
    for (const key of Object.keys(contract.references?.consumes ?? {})) {
      const item = { id: input[key] };
      await issueReferences(grant, { ...store, async put(_, value, _expires, check) {
        check();
        const token = crypto.randomUUID();
        records.set(token, value);
        return token;
      } }, issuer.right, { field: "id", kind: selected.kind }, [], {}, [item],
        { ancestors: [], expiresAt: Date.now() + 600_000, recheck: grant.recheck });
      input[key] = item.id;
    }
    return input;
  }
  return { open, grant, calls, reader: open([contract, issuer]), protect, store };
}

test("typed beta page preserves only declared nested fields and exact bound continuation", async t => {
  const contract = defineRead(list);
  const { grant, reader, calls, protect } = fixture(t, contract, request => Response.json(
    request.url.includes("$skip") ? { value: [{ ...row, metadata: null }] } : {
      value: [{ ...row, extra: "PRIVATE", metadata: { ...row.metadata, extra: "PRIVATE" },
        values: [{ ...row.values[0], extra: "PRIVATE" }] }],
      "@odata.nextLink": request.url + "&$skip=3",
    }));
  assert.equal(contract.operation.right, contract.right.id);
  assert.equal(contract.operation.args.additionalProperties, false);
  assert.match(contract.operation.js, /Array<\{n:number,ok:boolean\}>/);
  assert.equal(contract.transport.operationId, list.operationId);
  assert.equal(contract.transport.authority, list.op);
  const page = await reader.read(grant, list.op, await protect(args));
  assert.deepEqual(page, { items: [row], complete: false, cursor });
  const first = calls[0];
  assert.ok(first);
  assert.equal(first.method, "GET");
  assert.equal(first.redirect, "manual");
  assert.equal(first.headers.get("Prefer"), null);
  const url = new URL(first.url);
  assert.equal(url.origin + url.pathname, "https://graph.microsoft.com/beta/me/lists/A%3D/rows");
  assert.deepEqual(Object.fromEntries(url.searchParams), {
    $top: "5", $select: "title,metadata,values", $filter: "title eq 'Pat''s list & others'",
  });
  await assert.rejects(reader.read(grant, list.op, await protect({ ...args, listId: "B" }), cursor), { code: "invalid_cursor" });
  await assert.rejects(reader.read({ ...grant, rev: "prior" }, list.op, await protect(args), cursor), { code: "invalid_arguments" });
  assert.equal(calls.length, 1);
  assert.deepEqual(await reader.read(grant, list.op, await protect(args), cursor), { items: [{ ...row, metadata: null }], complete: true });
  assert.equal(calls[1]?.url, first.url + "&$skip=3");
});

test("an expanded read rejects a revision 1 cursor without invalidating the grant or protected input", async t => {
  const { grant, reader, calls, protect, store } = fixture(t, defineRead(list), request =>
    Response.json(request.url.includes("$skip") ? { value: [row] } : { value: [], "@odata.nextLink": request.url + "&$skip=1" }));
  const input = await protect(args);
  const page = await reader.read(grant, list.op, input);
  assert.equal(page.cursor, cursor);
  const current = await store.get(grant.lineage, cursor);
  assert.ok(current);
  const prior = JSON.parse(current);
  const binding = JSON.parse(prior.binding);
  // The transport sits between the right revision and the operation name.
  assert.deepEqual(binding.slice(9, 12), [list.revision, "2", list.op]);
  binding[10] = "1";
  prior.binding = JSON.stringify(binding);
  await store.put(grant.lineage, JSON.stringify(prior));
  await assert.rejects(reader.read(grant, list.op, input, cursor), { code: "invalid_cursor" });
  assert.equal(calls.length, 1);
  await store.put(grant.lineage, current);
  assert.deepEqual(await reader.read(grant, list.op, input, cursor), { items: [row], complete: true });
});

test("registered read-only POST sends only the specified JSON fields, with no alternate request on error", async t => {
  let response = Response.json({ count: 3, private: "PRIVATE" });
  const { grant, reader, calls } = fixture(t, defineRead(search), () => response);
  assert.deepEqual(await reader.read(grant, search.op, search.example), { items: [{ count: 3 }], complete: true });
  const call = calls[0];
  assert.ok(call);
  assert.equal(call.url, "https://graph.microsoft.com/v1.0/me/find");
  assert.equal(call.method, "POST");
  assert.equal(call.redirect, "manual");
  assert.equal(call.headers.get("Authorization"), "Bearer synthetic");
  assert.equal(call.headers.get("Content-Type"), "application/json");
  assert.equal(call.headers.get("Prefer"), null);
  assert.deepEqual(await call.json(), { searchText: "a" });
  await assert.rejects(reader.read(grant, search.op, search.example, cursor), { code: "invalid_cursor" });
  response = Response.json({ count: 1, "@odata.nextLink": call.url });
  await assert.rejects(reader.read(grant, search.op, search.example), { code: "provider_error" });
  response = Response.redirect("https://elsewhere.test");
  await assert.rejects(reader.read(grant, search.op, search.example), { code: "provider_error" });
  assert.equal(calls.length, 3);
});

test("offline catalog entries do not enable dispatch on the default reader", async t => {
  const { open, grant, calls } = fixture(t, defineRead(list), () => Response.json({}));
  const runtime = open();
  for (const { operation, right } of extraReads) {
    await assert.rejects(runtime.read({ ...grant, rights: [right] }, operation.op, operation.example), { code: "unavailable" });
  }
  assert.equal(calls.length, 0);
});

test("contract evidence, effect, local revision, target and scope are checked before dispatch", async t => {
  const contract = defineRead(list);
  const { open, grant, reader, calls, protect } = fixture(t, contract, () => Response.json({}));
  assert.throws(() => open([contract, contract]), /Duplicate/);
  assert.throws(() => open([{ ...contract }]), /Untrusted/);
  assert.throws(() => open([defineRead({ ...list, op: "mail.list" })]), /Duplicate/);
  await assert.rejects(open().read(grant, list.op, args), { code: "unavailable" });
  const { right } = contract;
  const otherTarget = defineRead({ ...list, target: "groups", path: "/groups/{list-id}/rows" });
  for (const allowed of [rights, [], [{ ...right, scopes: ["Mail.Read"] }], [{ ...right, revision: "2" }],
    [{ ...right, effect: "write" }], [{ ...right, limits: undefined }], [otherTarget.right]]) {
    await assert.rejects(reader.read({ ...grant, rights: allowed }, list.op, args), { code: "unavailable" });
  }
  const input = await protect(args);
  for (const change of [{ listId: ".." }, { listId: "a/b" }, { listId: "%2f" }, { version: "v1.0" }, { path: "/me" },
    { account: "other" }, { $filter: "raw" }, { $expand: "*" }, { title: null }, { limit: 11 }]) {
    await assert.rejects(reader.read(grant, list.op, { ...input, ...change }), { code: "invalid_arguments" });
  }
  const aborted = AbortSignal.abort();
  await assert.rejects(reader.read(grant, list.op, input, undefined, aborted), { name: "AbortError" });
  assert.equal(calls.length, 0);
});

test("unsafe descriptors fail at registration and changed response types cannot escape", async t => {
  for (const change of [{ path: "https://example.test/v1.0/me" }, { path: "/me/../users/{list-id}" },
    { path: list.path + "?custom=1" }, { version: "stable" }, { effect: "write" }, { method: "PATCH" },
    { args: { ...list.args, listId: "text" } }, { ids: {} }, { fields: { "@odata.nextLink": "string" } },
    { filter: { ...list.filter, field: "title or true" } }]) {
    assert.throws(() => defineRead(JSON.parse(JSON.stringify({ ...list, ...change }))));
  }
  assert.throws(() => defineRead({ ...search, sideEffectFree: "" }));
  const { reader, grant, calls, protect } = fixture(t, defineRead(list), () =>
    Response.json({ value: [{ ...row, values: [{ n: "PRIVATE", ok: true }] }] }));
  await assert.rejects(reader.read(grant, list.op, await protect(args)), { code: "provider_error" });
  assert.equal(calls.length, 1);
});

test("single reads verify the requested ID and never expose a continuation", async t => {
  const single = {
    ...list, path: "/me/lists/{list-id}", paging: "single", filter: undefined,
    args: { listId: "id" }, example: { listId: "A=" }, fields: { id: "id" },
  } as const;
  assert.throws(() => defineRead({ ...single, fields: { title: "string" } }));
  let response = { id: "other" };
  const { grant, reader, calls, protect } = fixture(t, defineRead(single), () => Response.json(response));
  const input = await protect(single.example);
  await assert.rejects(reader.read(grant, single.op, input), { code: "provider_error" });
  response = { id: "A=" };
  assert.deepEqual(await reader.read(grant, single.op, input), { items: [{ id: input.listId }], complete: true });
  assert.equal(calls[1]?.headers.get("Prefer"), null);
  assert.equal(new URL(calls[1]?.url ?? "").searchParams.has("$top"), false);
  await assert.rejects(reader.read(grant, single.op, input, cursor), { code: "invalid_cursor" });
  assert.equal(calls.length, 2);
});

test("filtered pages reject unrelated results and unsafe comparator types", async t => {
  assert.throws(() => defineRead({ ...list, filter: { ...list.filter, op: "ge" } }));
  assert.throws(() => defineRead({ ...list, filter: { ...list.filter, field: "hidden" } }));
  const numeric = {
    ...list, args: { listId: "id", minimum: "integer" }, example: { listId: "id", minimum: 4 },
    fields: { score: "number" }, filter: { field: "score", op: "ge", arg: "minimum" },
  } as const;
  let score = 3;
  const { grant, reader, calls, protect } = fixture(t, defineRead(numeric), () => Response.json({ value: [{ score }] }));
  await assert.rejects(reader.read(grant, list.op, await protect(numeric.example)), { code: "provider_error" });
  score = 4;
  const result = await reader.read(grant, list.op, await protect(numeric.example));
  assert.deepEqual(result.items, [{ score }]);
  assert.equal(new URL(calls[0]?.url ?? "").searchParams.get("$filter"), "score ge 4");
});

test("registered reads use the existing cancellation and post-fetch release gate", async t => {
  let live = true;
  const { reader, grant, calls } = fixture(t, defineRead(search), () => {
    live = false;
    reader.invalidate(grant.lineage);
    return Response.json({ count: 1 });
  });
  grant.recheck = () => { if (!live) throw Error("withdrawn"); };
  await assert.rejects(reader.read(grant, search.op, search.example), /withdrawn/);
  assert.ok(calls[0]?.signal.aborted);
  assert.equal(calls.length, 1);
});

test("timestamp predicates require ISO values and compare instants across offsets", () => {
  const date = defineRead({ ...list, args: { listId: "guid", before: "dateTime" },
    example: { listId: "00000000-0000-0000-0000-000000000001", before: "2026-01-01T00:00:00Z" },
    fields: { created: "string" }, filter: { field: "created", op: "le", arg: "before" } });
  const step = date.plan({ ...date.operation.example, listId: "00000000-0000-0000-0000-000000000001" });
  assert.equal(step.url.searchParams.get("$filter"), "created le 2026-01-01T00:00:00Z");
  assert.deepEqual(step.project({ created: "2026-01-01T01:00:00+01:00" }), { created: "2026-01-01T01:00:00+01:00" });
  assert.throws(() => step.project({ created: "1" }), { code: "provider_error" });
  assert.throws(() => step.project({ created: "2026-01-02T00:00:00Z" }), { code: "provider_error" });
  assert.throws(() => date.plan({ listId: "00000000-0000-0000-0000-000000000001", before: "today" }), { code: "invalid_arguments" });
});

test("typed Teams thread paths retain parent checks even with no select", async t => {
  const chatId = "19:meeting_A-_9@thread.v2";
  const channelId = "19:opaque@thread.tacv2";
  const chat = { ...list, path: "/chats/{chat-id}/messages", target: "chats", args: { chatId: "teamsChatId" },
    ids: { "chat-id": "chatId" }, consumes: { chatId: selected }, example: { chatId }, fields: { subject: { optional: { nullable: "string" } } },
    skipSelect: true, filter: undefined, matchArgs: { chatId: "chatId" } } as const;
  const contract = defineRead(chat);
  let next = "https://graph.microsoft.com/beta/chats/" + chatId + "/messages?$top=5&$skiptoken=abc";
  let actual = chatId;
  const { reader, grant, calls, protect } = fixture(t, contract, req => Response.json({
    value: [{ id: "1", chatId: actual, private: "PRIVATE" }], "@odata.nextLink": req.url === next ? undefined : next,
  }));
  for (const bad of [channelId, "19:../../@thread.v2", "19:%2f@thread.v2", chatId + "?x", "opaque"]) {
    await assert.rejects(reader.read(grant, list.op, { chatId: bad }), { code: "invalid_arguments" });
  }
  assert.match(contract.operation.js, /subject\?:/);
  const page = await reader.read(grant, list.op, await protect({ chatId }));
  assert.deepEqual(page, { items: [{}], complete: false, cursor });
  assert.equal(calls[0]?.url, "https://graph.microsoft.com/beta/chats/19%3Ameeting_A-_9%40thread.v2/messages?%24top=5");
  await reader.read(grant, list.op, await protect({ chatId }), cursor);
  assert.equal(calls[1]?.url, next);
  const valid = next;
  for (next of [valid.replace(":", "%3a"), valid.replace(chatId, channelId), valid.replace("$top=5&", "")]) {
    await assert.rejects(reader.read(grant, list.op, await protect({ chatId })), { code: "provider_error" });
  }
  actual = "19:other@thread.v2";
  next = valid;
  await assert.rejects(reader.read(grant, list.op, await protect({ chatId })), { code: "provider_error" });
  const channel = defineRead({ ...chat, args: { chatId: "teamsChannelId" }, skipSelect: undefined,
    produces, fields: { id: "teamsChannelId" }, matchArgs: { "channelIdentity.channelId": "chatId" }, example: { chatId: channelId } });
  const step = channel.plan({ chatId: channelId });
  assert.equal(step.url.searchParams.get("$select"), "id,channelIdentity");
  assert.deepEqual(step.project({ id: channelId, channelIdentity: { channelId } }), { id: channelId });
  assert.throws(() => step.project({ id: channelId, channelIdentity: { channelId: "other" } }), { code: "provider_error" });
  assert.throws(() => step.project({ id: chatId, channelIdentity: { channelId } }), { code: "provider_error" });
});

test("queryless pages have a hard row bound and can pin one continuation spelling", async t => {
  const contract = defineRead({ ...list, fields: { title: "string" }, args: { listId: "id" }, example: { listId: "A" },
    filter: undefined, skipTop: true, skipSelect: true, pagingKey: "$skipToken" });
  const first = "https://graph.microsoft.com/beta/me/lists/A/rows";
  let count = 11;
  let key = "$skipToken";
  const { reader, grant, calls, protect } = fixture(t, contract, () => Response.json({
    value: Array(count).fill(row), "@odata.nextLink": first + "?" + key + "=abc",
  }));
  await assert.rejects(reader.read(grant, list.op, { ...await protect({ listId: "A" }), limit: 1 }), { code: "invalid_arguments" });
  await assert.rejects(reader.read(grant, list.op, await protect({ listId: "A" })), { code: "too_large" });
  assert.equal(calls[0]?.url, first);
  count = 10;
  assert.equal((await reader.read(grant, list.op, await protect({ listId: "A" }))).cursor, cursor);
  key = "$skiptoken";
  await assert.rejects(reader.read(grant, list.op, await protect({ listId: "A" })), { code: "provider_error" });
});

test("drive ownership and local parent checks run before projection or reference issuance", async t => {
  const drive = defineRead({ ...template, path: "/me/drives", args: {}, ids: {}, filter: undefined, example: {},
    ownDrive: true, fields: { id: "driveId", driveType: "string" }, produces: { field: "id", kind: "fixture.drive" } });
  const id = "b!ab_-9876";
  let owner = "other";
  let driveType = "business";
  const { reader, grant, calls } = fixture(t, drive, () =>
    Response.json({ value: [{ id, driveType, owner: { user: { id: owner } } }] }));
  await assert.rejects(reader.read(grant, list.op, {}), { code: "provider_error" });
  owner = grant.identity.oid;
  driveType = "documentLibrary";
  await assert.rejects(reader.read(grant, list.op, {}), { code: "provider_error" });
  driveType = "business";
  const page = await reader.read(grant, list.op, {});
  assert.doesNotMatch(JSON.stringify(page), /ab_-9876|owner|subject/);
  assert.equal(new URL(calls[0]?.url ?? "").searchParams.get("$select"), "id,driveType,owner");
  const files = { ...template, path: "/drives/{drive-id}/root/children", target: "drives", ids: { "drive-id": "driveId" },
    args: { driveId: "driveId" }, filter: undefined, example: { driveId: id }, produces, fields: { id: "driveItemId" },
    localItem: true, consumes: { driveId: { kind: "fixture.drive", from: [list.op] } },
    matchArgs: { "parentReference.driveId": "driveId" } } as const;
  const step = defineRead(files).plan(files.example);
  assert.equal(step.url.pathname, "/beta/drives/b!ab_-9876/root/children");
  assert.equal(step.url.searchParams.get("$select"), "id,parentReference,remoteItem");
  const item = { id: "abcd!23", parentReference: { driveId: id } };
  assert.deepEqual(step.project(item), { id: item.id });
  for (const bad of [{ remoteItem: {} }, { remoteItem: false }, { parentReference: { driveId: "other" } },
    { parentReference: null }, { id: "abc!1/2" }]) {
    assert.throws(() => step.project({ ...item, ...bad }), { code: "provider_error" });
  }
  assert.throws(() => defineRead({ ...files, matchArgs: {} }));
  assert.throws(() => defineRead({ ...files, fields: { ...files.fields, remoteItem: "string" } }));
});

test("braced worksheet GUIDs stay on one path segment and cannot switch to names", () => {
  const sheetId = "{AAAAAAAA-0000-0000-0000-000000000001}";
  const sheet = defineRead({ ...template, path: "/me/worksheets/{id|name}", paging: "single",
    fields: { id: "bracedGuid" }, args: { sheetId: "bracedGuid" }, ids: { "id|name": "sheetId" }, consumes: { sheetId: selected },
    example: { sheetId }, filter: undefined });
  const step = sheet.plan({ sheetId });
  assert.equal(step.url.pathname, "/beta/me/worksheets/" + encodeURIComponent(sheetId));
  assert.deepEqual(step.project({ id: sheetId }), { id: sheetId });
  for (const bad of ["Sheet1", sheetId + "/table", encodeURIComponent(sheetId), sheetId.slice(1, -1)]) {
    assert.throws(() => sheet.plan({ sheetId: bad }), { code: "invalid_arguments" });
  }
});

test("nested meeting ID filters verify the returned scalar and strip the passcode", () => {
  const find = { ...template, path: "/me/onlineMeetings", args: { joinMeetingId: "id" }, ids: {},
    version: "v1.0", scope: "OnlineMeetings.Read", op: "meetings.online.find", documentation: "onlinemeeting-get",
    operationId: "me.ListOnlineMeetings", produces: { field: "id", kind: "meetings.online" },
    fields: { id: "id", joinMeetingIdSettings: { joinMeetingId: "id" } },
    example: { joinMeetingId: "1234567890" }, skipSelect: true, skipTop: true,
    filter: { field: "joinMeetingIdSettings/joinMeetingId", op: "eq", arg: "joinMeetingId" } } as const;
  for (const change of [
    { fields: { ...find.fields, alternate: { joinMeetingId: "id" } } },
    { fields: { ...find.fields, joinMeetingIdSettings: { joinMeetingId: "id", parentId: "id" } } },
    { args: { joinMeetingId: "text" } },
  ] as const) assert.throws(() => defineRead({ ...find, ...change }));
  const step = defineRead(find).plan(find.example);
  assert.deepEqual(Object.fromEntries(step.url.searchParams), { $filter: "joinMeetingIdSettings/joinMeetingId eq '1234567890'" });
  const row = { id: "y", joinMeetingIdSettings: { joinMeetingId: "1234567890" } };
  assert.deepEqual(step.project({ ...row, joinMeetingIdSettings: { ...row.joinMeetingIdSettings, passcode: "SECRET" } }), row);
  assert.throws(() => step.project({ ...row, joinMeetingIdSettings: { joinMeetingId: "other" } }), { code: "provider_error" });
  for (const field of ["joinMeetingIdSettings/passcode", "joinMeetingIdSettings/../id", "joinMeetingIdSettings/any(x)"]) {
    assert.throws(() => defineRead({ ...find, filter: { ...find.filter, field } }));
  }
});

test("only the typed channel page accepts a canonical encoded token/range and unchanged query", async t => {
  const example = { teamId: "00000000-0000-0000-0000-000000000001", channelId: "19:abc@thread.tacv2" };
  const channel = { ...template, target: "teams", path: "/teams/{team-id}/channels/{channel-id}/messages", example,
    args: { teamId: "guid", channelId: "teamsChannelId" }, ids: { "team-id": "teamId", "channel-id": "channelId" },
    consumes: { teamId: selected, channelId: selected }, filter: undefined, documentation: "channel-list-messages", skipSelect: true, pagingKey: "$skiptoken", channelToken: true,
    produces, fields: { id: "id" } } as const;
  const contract = defineRead(channel);
  assert.throws(() => defineRead({ ...channel, path: channel.path + "/replies" }));
  const array = [{ token: "+RID:~abc/123==#RT:1#ISV:2", range: { min: "1234ABCDEF5678", max: "5678ABCDEF1234" } }];
  const raw = JSON.stringify(array);
  const first = contract.plan(example).url.href.replace("%3A", ":").replace("%40", "@");
  const next = first + "&$skiptoken=" + encodeURIComponent(raw).replaceAll("%3A", "%3a");
  let link = next;
  const { reader, grant, calls, protect } = fixture(t, contract, req => Response.json({
    value: [], "@odata.nextLink": req.url === next ? undefined : link,
  }));
  await reader.read(grant, list.op, await protect(example));
  await reader.read(grant, list.op, await protect(example), cursor);
  assert.equal(calls[1]?.url, next);
  for (link of [next.replace("%24top=5&", ""), next + "&$expand=x", next.replace("abc@", "else@"),
    next.replace("%5B", "["), next.replace("%2B", "%252B"), next.replace("min", "max"),
    next.replace("RID", "URL"), next.replace("1234AB", "123"), next.replace("range", "url"),
    first + "&$skiptoken=" + encodeURIComponent(JSON.stringify([...array, ...array]))]) {
    await assert.rejects(reader.read(grant, list.op, await protect(example)), { code: "provider_error" });
  }
});

test("nested local item issuance checks the immediate folder and keeps the drive as ID namespace", () => {
  const folder = { ...template, path: "/drives/{drive-id}/items/{driveItem-id}/children", target: "drives",
    ids: { "drive-id": "driveId", "driveItem-id": "driveItemId" }, args: { driveId: "driveId", driveItemId: "driveItemId" },
    filter: undefined, example: { driveId: "b!drive", driveItemId: "parent" }, fields: { id: "driveItemId" },
    localItem: true, consumes: { driveId: { kind: "files.drive", from: ["files.drives.list"] },
      driveItemId: { kind: "files.driveItem", from: ["files.children"], parents: ["driveId"] } },
    produces: { field: "id", kind: "files.driveItem" },
    matchArgs: { "parentReference.driveId": "driveId", "parentReference.id": "driveItemId" } } as const;
  assert.throws(() => defineRead({ ...folder, matchArgs: { "parentReference.driveId": "driveId" } }));
  const contract = defineRead(folder);
  assert.deepEqual(contract.references?.parents, ["driveId"]);
  const step = contract.plan(folder.example);
  const row = { id: "child", parentReference: { driveId: "b!drive", id: "parent" } };
  assert.deepEqual(step.project(row), { id: "child" });
  assert.throws(() => step.project({ ...row, parentReference: { ...row.parentReference, id: "wrong" } }),
    { code: "provider_error" });
});

test("site identity requires matching tenant, site collection and web IDs before release", () => {
  const siteId = "AAAAA000-0000-0000-0000-000000000001";
  const webId = "00000000-0000-0000-0000-000000000002";
  const tenantId = "00000000-0000-0000-0000-000000000003";
  const id = ["example.sharepoint.com", siteId, webId].join(",");
  const site = { ...template, path: "/me/followedSites", tenantSite: true, args: {}, ids: {}, filter: undefined,
    example: {}, produces, fields: { id: "siteId" } } as const;
  const step = defineRead(site).plan({}, { tid: tenantId });
  const sharepointIds = { siteId: siteId.toLowerCase(), webId, tenantId };
  assert.equal(step.url.searchParams.get("$select"), "id,sharepointIds");
  assert.deepEqual(step.project({ id, sharepointIds }), { id });
  for (const bad of [{ siteId: webId }, { webId: siteId }, { tenantId: siteId }, { tenantId: undefined }]) {
    assert.throws(() => step.project({ id, sharepointIds: { ...sharepointIds, ...bad } }), { code: "provider_error" });
  }
  for (const host of ["a.b.sharepoint.com", "example.test", "-a.sharepoint.com", "name@a.sharepoint.com"]) {
    assert.throws(() => step.project({ id: [host, siteId, webId].join(","), sharepointIds }), { code: "provider_error" });
  }
  const version = defineRead({ ...site, tenantSite: undefined, fields: { id: "versionId" } }).plan({});
  const item = defineRead({ ...site, tenantSite: undefined, fields: { item: "listItemId" },
    produces: { field: "item", kind: "fixture.listItem" } }).plan({});
  assert.deepEqual(version.project({ id: "3.0" }), { id: "3.0" });
  assert.deepEqual(item.project({ item: "1" }), { item: "1" });
  for (const id of ["..", "2"]) assert.throws(() => version.project({ id }), { code: "provider_error" });
  for (const bad of ["01", "0"]) assert.throws(() => item.project({ item: bad }), { code: "provider_error" });
});

test("notebook ownership is checked on filtered lists and on every individual result", () => {
  const notebooks = { ...template, path: "/me/onenote/notebooks", args: {}, ids: {}, filter: undefined, example: {},
    ownNotebook: true, produces, fields: { id: "id" } } as const;
  const page = defineRead(notebooks).plan({});
  const single = defineRead({ ...notebooks, path: notebooks.path + "/{notebook-id}", paging: "single",
    args: { notebookId: "id" }, ids: { "notebook-id": "notebookId" }, consumes: { notebookId: selected }, example: { notebookId: "one" } }).plan({ notebookId: "one" });
  assert.equal(page.url.searchParams.get("$filter"), "userRole eq 'Owner'");
  assert.equal(single.url.searchParams.has("$filter"), false);
  for (const step of [page, single]) {
    assert.equal(step.url.searchParams.get("$select"), "id,userRole");
    assert.deepEqual(step.project({ id: "one", userRole: "Owner" }), { id: "one" });
    for (const userRole of ["Contributor", "Reader", "None", undefined]) {
      assert.throws(() => step.project({ id: "one", userRole }), { code: "provider_error" });
    }
  }
});

test("only a declared OneNote parent may be expanded for the response check", () => {
  const sections = { ...template, path: "/me/onenote/sectionGroups/{group}/sections", ids: { group: "groupId" }, consumes: { groupId: selected },
    args: { groupId: "id" }, filter: undefined, example: { groupId: "grp" }, produces, fields: { id: "id" },
    expandParent: "parentSectionGroup", matchArgs: { "parentSectionGroup.id": "groupId" } } as const;
  const step = defineRead(sections).plan(sections.example);
  assert.equal(step.url.searchParams.get("$expand"), "parentSectionGroup");
  assert.equal(step.url.searchParams.get("$select"), "id");
  assert.deepEqual(step.project({ id: "one", parentSectionGroup: { id: "grp", extra: "hidden" } }), { id: "one" });
  assert.throws(() => step.project({ id: "one", parentSectionGroup: { id: "other" } }), { code: "provider_error" });
  assert.throws(() => defineRead({ ...sections, expandParent: "parentNotebook" }));
  assert.throws(() => defineRead({ ...sections, matchArgs: undefined }));
});

const windowArgs = { startDateTime: "2026-06-01T01:30:00+01:30", endDateTime: "2026-06-01T01:00:00Z" };
const calendarView = {
  ...template, path: "/me/calendar/calendarView", calendarWindow: true, produces, fields: { id: "id" }, filter: undefined,
  args: { startDateTime: "dateTime", endDateTime: "dateTime" }, example: windowArgs, ids: {},
} as const;

test("calendar windows are ordered, bounded instants preserved on every cursor request", async t => {
  const contract = defineRead(calendarView);
  let drift = false;
  const { grant, reader, calls } = fixture(t, contract, request => Response.json({ value: [],
    "@odata.nextLink": (drift ? request.url.replace("2026", "2027") : request.url) + "&$skip=1" }));
  for (const endDateTime of ["2026-06-01T00:00:00Z", "2026-06-01T01:00:00+02:00", "2026-07-02T00:00:00.001Z",
    "2026-06-01", "2026-06-31T01:00:00Z", "2026-06-01T01:00:00Z&$expand=*"]) {
    await assert.rejects(reader.read(grant, list.op, { ...windowArgs, endDateTime }), { code: "invalid_arguments" });
  }
  assert.equal(calls.length, 0);
  assert.equal((await reader.read(grant, list.op, windowArgs)).cursor, cursor);
  assert.deepEqual(Object.fromEntries(new URL(calls[0]?.url ?? "").searchParams), { ...windowArgs, $select: "id", $top: "5" });
  drift = true;
  await assert.rejects(reader.read(grant, list.op, windowArgs), { code: "provider_error" });
  assert.throws(() => defineRead({ ...calendarView, path: "/me/events" }));
});

test("calendar list references cannot cross creator, shared or default-calendar boundaries", async t => {
  const named = { ...template, path: "/me/calendars", args: {}, example: {}, ids: {}, fields: { id: "id", name: "string" },
    filter: undefined, calendarShared: false, produces: { kind: "calendar.created", field: "id" } } as const;
  const contract = defineRead(named);
  const own = { id: "a", name: "own", canShare: true, isSharedWithMe: false, isDefaultCalendar: false };
  const shared = { ...own, id: "b", name: "shared", canShare: false, isSharedWithMe: true };
  const mixed: unknown[] = [own, shared, { ...own, canShare: false }, { ...own, isDefaultCalendar: true }];
  const { reader, grant, calls } = fixture(t, contract, () => Response.json({ value: mixed }));
  const page = await reader.read(grant, list.op, {});
  assert.equal(page.items.length, 1);
  assert.equal(page.items[0]?.name, "own");
  assert.match(String(page.items[0]?.id), /^ref_/);
  assert.equal(new URL(calls[0]?.url ?? "").searchParams.get("$select"), "id,name,isSharedWithMe,canShare,isDefaultCalendar");
  const sharedOnly = defineRead({ ...named, calendarShared: true });
  assert.notEqual(contract.right.limits, sharedOnly.right.limits);
  assert.deepEqual(sharedOnly.plan({}).constrain(mixed), [shared]);
  mixed.push({ ...own, canShare: undefined });
  await assert.rejects(reader.read(grant, list.op, {}), { code: "provider_error" });
});

test("fixed getSchedule sends UTC and discloses only validated half-hour slots in requested address order", async t => {
  const args = { ...windowArgs, schedules: ["a@example.org", "b@example.org"] };
  const schedule = { ...search, path: "/me/calendar/getSchedule", paging: "page", schedule: true,
    documentation: "calendar-getschedule", example: args, args: { ...calendarView.args, schedules: "smtpList" },
    body: { schedules: "schedules", startTime: "startDateTime", endTime: "endDateTime" },
    fields: { scheduleId: "string", availabilityView: "string" } } as const;
  const contract = defineRead(schedule);
  const a = { scheduleId: "A@example.org", availabilityView: "00", scheduleItems: [{ subject: "private" }] };
  const b = { scheduleId: "b@example.org", availabilityView: "23" };
  let rows: unknown[] = [b, a];
  const { reader, grant, calls } = fixture(t, contract, () => Response.json({ value: rows }));
  for (const change of [{ schedules: [] }, { schedules: ["a@example.org", "A@example.org"] }, { schedules: Array(6).fill("a@example.org") },
    { schedules: ["Name <a@example.org>"] }, { schedules: ["abc@a.example\n"] }, { limit: 1 }, { timeZone: "UTC" },
    { endDateTime: "2026-06-01T01:01:00Z" }, { availabilityViewInterval: 5 }]) {
    await assert.rejects(reader.read(grant, search.op, { ...args, ...change }), { code: "invalid_arguments" });
  }
  assert.equal(calls.length, 0);
  assert.deepEqual(await reader.read(grant, search.op, args), {
    items: [{ scheduleId: "a@example.org", availabilityView: "00" }, b], complete: true,
  });
  assert.equal(calls[0]?.url, "https://graph.microsoft.com/v1.0/me/calendar/getSchedule");
  assert.deepEqual(await calls[0]?.json(), { schedules: args.schedules, availabilityViewInterval: 30,
    startTime: { dateTime: "2026-06-01T00:00:00.000", timeZone: "UTC" }, endTime: { dateTime: "2026-06-01T01:00:00.000", timeZone: "UTC" } });
  for (rows of [[a], [a, a], [b, { ...a, error: {} }], [b, { ...a, scheduleId: "other@example.org" }],
    [b, { ...a, availabilityView: "1" }], [b, { ...a, availabilityView: "04" }]]) {
    await assert.rejects(reader.read(grant, search.op, args), { code: "provider_error" });
  }
  assert.throws(() => defineRead({ ...schedule, fields: { ...schedule.fields, scheduleItems: "string" } }));
});

test("composite site ID continuations accept literal commas only at the same canonical ID", async t => {
  const guid = "00000000-0000-0000-0000-000000000001";
  const siteId = ["example.sharepoint.com", guid, guid].join(",");
  const contract = defineRead({ ...template, target: "sites", path: "/sites/{site-id}/lists", produces, fields: { id: "id" },
    args: { siteId: "siteId" }, ids: { "site-id": "siteId" }, consumes: { siteId: selected }, filter: undefined, example: { siteId } });
  let drift = false;
  const { reader, grant, protect } = fixture(t, contract, req => Response.json({ value: [],
    "@odata.nextLink": req.url.replaceAll("%2C", drift ? "%2F" : ",") + "&$skip=1" }));
  assert.equal((await reader.read(grant, list.op, await protect({ siteId }))).cursor, cursor);
  drift = true;
  await assert.rejects(reader.read(grant, list.op, await protect({ siteId })), { code: "provider_error" });
});

test("directory lookups use one exact SMTP value, including case-sensitive response checks", () => {
  const lookup = { ...template, version: "v1.0", target: "users", path: "/users", args: { email: "smtp" }, ids: {},
    scope: "User.ReadBasic.All", documentation: "user-list", example: { email: "a@example.org" },
    filter: { field: "mail", op: "eq", arg: "email" }, fields: { mail: "string" } } as const;
  const read = defineRead(lookup);
  const step = read.plan(lookup.example);
  assert.equal(step.url.searchParams.get("$filter"), "mail eq 'a@example.org'");
  assert.deepEqual(step.project({ mail: "a@example.org", id: "other" }), { mail: "a@example.org" });
  assert.throws(() => step.project({ mail: "A@example.org" }), { code: "provider_error" });
  assert.throws(() => read.plan({ email: "a@example.org' or true" }), { code: "invalid_arguments" });
  assert.throws(() => defineRead({ ...lookup, fields: { ...lookup.fields, id: "id" } }));
});

test("custom contact folders require explicit null and never expose known default IDs", async t => {
  const contract = defineRead({ ...template, path: "/me/contactFolders", args: {}, ids: {}, filter: undefined, example: {},
    customContactFolder: true, fields: { id: "id" }, scope: "Contacts.Read", produces: { field: "id", kind: "people.folder" } });
  const rows: unknown[] = [{ id: "default", wellKnownName: "contacts" }, { id: "custom", wellKnownName: null }];
  const { reader, grant, calls } = fixture(t, contract, () => Response.json({ value: rows }));
  const page = await reader.read(grant, list.op, {});
  assert.equal(page.items.length, 1);
  assert.match(String(page.items[0]?.id), /^ref_/);
  assert.equal(new URL(calls[0]?.url ?? "").searchParams.get("$select"), "id,wellKnownName");
  rows.push({ id: "unknown" });
  await assert.rejects(reader.read(grant, list.op, {}), { code: "provider_error" });
});

test("shared notebooks require an explicit Reader or Contributor role and sharing state", () => {
  const spec = { ...template, path: "/me/onenote/notebooks", args: {}, ids: {}, filter: undefined, example: {},
    sharedNotebook: true, produces, fields: { id: "id" } } as const;
  assert.throws(() => defineRead({ ...spec, ownNotebook: true }));
  const step = defineRead(spec).plan({});
  assert.equal(step.url.searchParams.get("$filter"), "userRole eq 'Reader' or userRole eq 'Contributor'");
  assert.equal(step.url.searchParams.get("$select"), "id,userRole,isShared");
  for (const userRole of ["Reader", "Contributor"]) {
    assert.deepEqual(step.project({ id: "one", userRole, isShared: true }), { id: "one" });
  }
  for (const bad of [{ userRole: "Owner" }, { isShared: false }, { userRole: "None" }, { isShared: null }]) {
    assert.throws(() => step.project({ id: "one", userRole: "Reader", isShared: true, ...bad }), { code: "provider_error" });
  }
});

const deltaPath = "/me/planner/tasks/delta";
const delta = {
  ...template, path: deltaPath, version: "beta", source: "Planner", scope: "Tasks.Read", op: "tasks.planner.assignedDelta",
  target: "me", documentation: "plannertask-delta", operationId: "beta:api/plannertask-delta.md#GET " + deltaPath,
  args: undefined, ids: undefined, filter: undefined, example: {}, fields: taskFields("delta"),
  taskData: "delta", paging: "page", skipSelect: true, skipTop: true, pagingKey: "$skipToken",
  produces: { field: "id", kind: "tasks.planner.deltaTask" },
} as const;

test("Planner delta cursors are separate from pages, expire locally and cannot change the provider query", async t => {
  let now = Date.now();
  const deadline = now + 600_000;
  t.mock.method(Date, "now", () => now);
  const root = "https://graph.microsoft.com/beta" + deltaPath;
  const next = root + "?$skipToken=page";
  const state = root + "?%24expand=details&%24deltatoken=0%257eabcd";
  const contract = defineRead(delta);
  const { reader, grant, calls } = fixture(t, contract, req => Response.json(req.url === root ?
    { value: [], "@odata.nextLink": next } :
    { value: [], "@odata.deltaLink": state }));
  assert.match(contract.operation.js, /deltaCursor\?:string/);
  const page = await reader.read(grant, delta.op, {});
  assert.deepEqual(page, { items: [], complete: false, cursor });
  now = deadline - 10;
  const final = await reader.read(grant, delta.op, {}, page.cursor);
  assert.equal(pageExpiry(final), deadline);
  assert.deepEqual(final, { items: [], complete: true, deltaCursor: cursor });
  await assert.rejects(reader.read({ ...grant, rev: "changed" }, delta.op, {}, final.deltaCursor), { code: "invalid_cursor" });
  now = deadline - 1;
  assert.equal(pageExpiry(await reader.read(grant, delta.op, {}, final.deltaCursor)), deadline);
  assert.deepEqual(calls.map(req => req.url), [root, next, state]);
  now = deadline;
  await assert.rejects(reader.read(grant, delta.op, {}, final.deltaCursor), { code: "invalid_cursor" });
  assert.equal(calls.length, 3);
});

test("delta links cannot enter ordinary reads, disclose expanded data or mix with pagination", async t => {
  const root = "https://graph.microsoft.com/beta" + deltaPath;
  const state = root + "?$deltaToken=abc";
  let data: Record<string, string> = {};
  const { reader, grant } = fixture(t, defineRead(delta), () =>
    Response.json({ ...data, value: [{ id: "private", "@removed": { reason: "deleted" }, details: { private: "hidden" } }] }));
  for (data of [{}, { "@odata.deltaLink": state, "@odata.nextLink": root + "?$skipToken=a" },
    { "@odata.deltaLink": state.replace("graph.microsoft.com", "example.invalid") },
    { "@odata.deltaLink": state + "&$expand=secret" }, { "@odata.nextLink": state }]) {
    await assert.rejects(reader.read(grant, delta.op, {}), { code: "provider_error" });
  }
  data = { "@odata.deltaLink": state };
  const final = await reader.read(grant, delta.op, {});
  assert.equal(final.items[0]?.removed, true);
  assert.doesNotMatch(JSON.stringify(final), /private|hidden|graph.microsoft/);
  assert.throws(() => defineRead({ ...delta, path: "/me/messages" }));
});

test("read-only lists never accept an unsolicited delta state", async t => {
  const { reader, grant, protect } = fixture(t, defineRead(list), req =>
    Response.json({ value: [], "@odata.deltaLink": req.url + "&$deltaToken=secret" }));
  await assert.rejects(reader.read(grant, list.op, await protect(args)), { code: "provider_error" });
});

test("path selectors require protected references except for one explicit delegated folder lookup", () => {
  for (const contract of extraReads) {
    const { args, ids, sharedResource } = JSON.parse(contract.transport.preconditions);
    for (const selector of Object.values<string>(ids ?? {})) {
      if (contract.transport.id === "people.shared.folder" && selector === "knownFolder") {
        assert.equal(contract.transport.path, "/users/{user-id}/contactFolders/{contactFolder-id}");
        assert.equal(contract.transport.scope, "Contacts.Read.Shared");
        assert.equal(sharedResource, "people");
        assert.deepEqual(args, { userId: "guid", knownFolder: "id" });
        assert.deepEqual(ids, { "user-id": "userId", "contactFolder-id": "knownFolder" });
        assert.deepEqual(contract.references?.consumes, { userId: { kind: "people.member", from: ["people.directory.member"] } });
        assert.deepEqual(contract.references?.produces, { field: "id", kind: "people.sharedFolder" });
        continue;
      }
      assert.ok(args[selector] && contract.references?.consumes?.[selector], contract.transport.id + " " + selector);
    }
  }
  assert.throws(() => defineRead(template));
  assert.throws(() => defineRead({ ...list, args: { ...list.args, itemId: "id" }, ids: { ...list.ids, item: "itemId" },
    path: list.path + "/{item}", example: { ...args, itemId: "item" } }));
  assert.throws(() => defineRead({ ...search, args: { term: "id" } }));
  assert.throws(() => defineRead({ ...template, path: "/me/onlineMeetings", args: { joinMeetingId: "id" }, ids: {},
    example: { joinMeetingId: "12345" }, skipSelect: true, skipTop: true, fields: { joinMeetingIdSettings: { joinMeetingId: "id" } },
    filter: { field: "joinMeetingIdSettings/joinMeetingId", op: "eq", arg: "joinMeetingId" } }));
});

test("projected IDs must be sealed or restored from the verified terminal input", () => {
  const invalid: ReadSpec["fields"][] = [{ id: "id" }, { id: "string" }, { id: { nullable: "guid" } },
    { nested: [{ id: "string" }] }, { nested: { optional: { nullable: { id: "guid" } } } }];
  for (const fields of invalid) {
    assert.throws(() => defineRead({ ...list, fields: { title: "string", ...fields } }));
  }
  assert.throws(() => defineRead({ ...list, fields: { id: "id", alt: "guid", title: "string" },
    produces: { field: "alt", kind: "fixture.other" } }));
  for (const { transport, references } of extraReads) {
    if (Object.hasOwn(JSON.parse(transport.projection), "id")) {
      assert.ok(references?.produces?.field === "id" ||
        references?.itemKey && references.consumes?.[references.itemKey], transport.id);
    }
  }
});

test("calendar group windows keep group, calendar and series references separate", () => {
  const calendarGroupId = { kind: "calendar.group", from: ["calendar.groups.list"] };
  const calendarId = { kind: "calendar.groupOwned", from: ["calendar.groups.calendars"], parents: ["calendarGroupId"] };
  const eventId = { kind: "calendar.groupEvent", from: ["calendar.groups.events", "calendar.groups.view"],
    parents: ["calendarGroupId", "calendarId"] };
  const path = "/me/calendarGroups/{calendarGroup-id}/calendars/{calendar-id}";
  const view = {
    ...calendarView, op: "calendar.groups.view", version: "v1.0", scope: "Calendars.ReadBasic",
    operationId: "me.calendarGroups.calendars.ListCalendarView", path: path + "/calendarView",
    documentation: "calendar-list-calendarview", produces: { field: "id", kind: "calendar.groupEvent" },
    ids: { "calendarGroup-id": "calendarGroupId", "calendar-id": "calendarId" }, consumes: { calendarGroupId, calendarId },
    args: { ...calendarView.args, calendarGroupId: "id", calendarId: "id" },
    example: { ...windowArgs, calendarGroupId: "G", calendarId: "C" },
  } as const;
  const occurrences = {
    ...view, op: "calendar.groups.instances", operationId: "me.calendarGroups.calendars.events.ListInstances",
    path: path + "/events/{event-id}/instances", documentation: "event-list-instances",
    ids: { ...view.ids, "event-id": "eventId" }, args: { ...view.args, eventId: "id" },
    produces: { field: "id", kind: "calendar.groupInstance" }, consumes: { ...view.consumes, eventId },
    example: { ...view.example, eventId: "E" },
  } as const;
  for (const spec of [view, occurrences]) {
    const compiled = defineRead(spec);
    assert.throws(() => compiled.references?.parse(spec.example), { code: "invalid_arguments" });
    const step = compiled.plan(spec.example);
    assert.equal(step.url.searchParams.get("startDateTime"), windowArgs.startDateTime);
    assert.equal(step.url.pathname, "/v1.0/me/calendarGroups/G/calendars/C/" + (spec === view ? "calendarView" : "events/E/instances"));
    assert.throws(() => defineRead({ ...spec, calendarWindow: undefined }));
    assert.throws(() => defineRead({ ...spec, consumes: { ...spec.consumes, calendarId: { ...calendarId, parents: [] } } }));
  }
});

test("work hours only interpolate bounded UTC timestamps into the fixed function", () => {
  const time = { dateTime: "string", timeZone: "string" } as const;
  const hours = { ...calendarView, version: "v1.0", op: "calendar.work.occurrences", scope: "Calendars.Read",
    operationId: "me.settings.workHoursAndLocations.occurrencesView", documentation: "workhoursandlocationssetting-occurrencesview",
    path: "/me/settings/workHoursAndLocations/occurrencesView(startDateTime='{startDateTime}',endDateTime='{endDateTime}')",
    example: { ...windowArgs, startDateTime: "2026-06-01T00:00:00Z" }, produces: undefined,
    fields: { start: time, end: time, workLocationType: "string" } } as const;
  const read = defineRead(hours);
  const { url } = read.plan(hours.example);
  assert.equal(url.pathname, "/v1.0/me/settings/workHoursAndLocations/occurrencesView(startDateTime='2026-06-01T00:00:00Z',endDateTime='2026-06-01T01:00:00Z')");
  assert.deepEqual(Object.fromEntries(url.searchParams), { $select: "start,end,workLocationType", $top: "5" });
  for (const endDateTime of ["2026-06-01T01:00:00+00:00", "2026-06-01T02:00:00Z')", "2026-07-03T01:00:00Z"]) {
    assert.throws(() => read.plan({ ...hours.example, endDateTime }), { code: "invalid_arguments" });
  }
  assert.throws(() => defineRead({ ...hours, path: hours.path.replace("occurrencesView", "other") }));
  assert.throws(() => defineRead({ ...hours, fields: { ...hours.fields, recurrenceId: "string" } }));
});

test("site search accepts literal words and only returns sites with current tenant evidence", () => {
  const tid = "12345678-1234-4321-8123-123456789abc";
  const siteId = "example.sharepoint.com," + tid + "," + tid;
  const text = { optional: { nullable: "string" } } as const;
  const spec = {
    ...template, op: "sharepoint.sites.search", target: "sites", path: "/sites", args: { query: "text" }, ids: {},
    operationId: "sites.site.ListSite", documentation: "site-search", scope: "Sites.Read.All", version: "v1.0",
    tenantSite: true, siteSearch: true, filter: undefined, example: { query: "Team 東京" },
    produces: { field: "id", kind: "sharepoint.site" },
    fields: { id: "siteId", displayName: text, name: text, lastModifiedDateTime: text },
  } as const;
  const compiled = defineRead(spec);
  const { project, url } = compiled.plan(spec.example, { tid });
  assert.deepEqual(Object.fromEntries(url.searchParams), { search: "Team 東京",
    $select: "id,displayName,name,lastModifiedDateTime,sharepointIds", $top: "5" });
  const ids = { siteId: tid, webId: tid, tenantId: tid };
  assert.deepEqual(project({ id: siteId, sharepointIds: ids, webUrl: "hidden" }), { id: siteId });
  assert.throws(() => project({ id: siteId, sharepointIds: { ...ids, tenantId: "other" } }), { code: "provider_error" });
  for (const query of ["", "a", "aa  bb", "aa*", "aa or bb", "path:x", "ab?x", "a#b", "ＡＢ", "AND", "a".repeat(81)]) {
    assert.throws(() => compiled.plan({ query }), { code: "invalid_arguments" });
  }
  assert.throws(() => defineRead({ ...spec, tenantSite: undefined }));
  assert.throws(() => defineRead({ ...spec, siteSearch: undefined }));
  assert.throws(() => defineRead({ ...spec, fields: { ...spec.fields, webUrl: "string" } }));
});

test("an item title selects one fixed column under site, list and item proofs", () => {
  const guid = "12345678-1234-4321-8123-123456789abc";
  const site = "example.sharepoint.com," + guid + "," + guid;
  const siteId = { kind: "sharepoint.site", from: ["sharepoint.sites.followed", "sharepoint.sites.root", "sharepoint.sites.get"] };
  const listId = { kind: "sharepoint.lists.list", from: ["sharepoint.lists.list"], parents: ["siteId"] };
  const itemId = { kind: "sharepoint.items.list", from: ["sharepoint.items.list"], parents: ["siteId", "listId"] };
  const spec = {
    ...template, op: "sharepoint.items.title", target: "sites", path: "/sites/{site-id}/lists/{list-id}/items/{listItem-id}",
    operationId: "sites.lists.GetItems", documentation: "listitem-get", version: "v1.0", scope: "Sites.Read.All",
    args: { siteId: "siteId", listId: "guid", itemId: "listItemId" },
    ids: { "site-id": "siteId", "list-id": "listId", "listItem-id": "itemId" }, consumes: { siteId, listId, itemId },
    listTitle: true, paging: "single", filter: undefined, example: { siteId: site, listId: guid, itemId: "7" },
    fields: { id: "listItemId", fields: { Title: { nullable: "string" } } },
  } as const;
  const compiled = defineRead(spec);
  const { url, project } = compiled.plan(spec.example);
  assert.deepEqual(Object.fromEntries(url.searchParams), { $select: "id", $expand: "fields(select=Title)" });
  assert.deepEqual(project({ id: "7", fields: { Title: "Meeting", Notes: "hidden" } }), { id: "7", fields: { Title: "Meeting" } });
  assert.throws(() => project({ id: "8", fields: { Title: null } }), { code: "provider_error" });
  assert.throws(() => compiled.references?.parse(spec.example), { code: "invalid_arguments" });
  assert.throws(() => defineRead({ ...spec, listTitle: undefined }));
  assert.throws(() => defineRead({ ...spec, consumes: { ...spec.consumes, siteId: { ...siteId, from: ["sharepoint.sites.search"] } } }));
  assert.throws(() => defineRead({ ...spec, fields: { ...spec.fields, fields: { Title: "string", Notes: "string" } } }));
});

test("identifier grammars cannot leave a read as unprotected aliases or nested fields", () => {
  const fields = { title: "string", id: "id" } as const;
  const producer = { ...list, fields, produces };
  const terminal = { ...list, path: "/me/lists/{list-id}", paging: "single", fields } as const;
  for (const kind of Object.keys(identifiers) as (keyof typeof identifiers)[]) {
    const unsealed: ReadSpec["fields"][] = [
      { parentId: kind }, { arbitrary: kind }, { parent: { optional: kind } },
      { parent: { nullable: kind } }, { parents: [kind] },
      { tree: { optional: { nullable: [{ parentId: kind }] } } },
    ];
    for (const field of unsealed) {
      for (const spec of [producer, terminal]) assert.throws(() => defineRead({ ...spec, fields: { ...fields, ...field } }));
    }
    const alias = defineRead({ ...list, fields: { title: "string", parentId: kind },
      produces: { field: "parentId", kind: "fixture.parent" } });
    assert.equal(alias.references?.produces?.field, "parentId");
  }
  assert.throws(() => defineRead({ ...list, fields: { title: "string", parentId: "id" } }));
  assert.throws(() => defineRead({ ...list, fields: { title: "string", joinMeetingIdSettings: { joinMeetingId: "id" } } }));
});

test("only the signed-in account can fill the exact beta Planner unified task and plan paths", () => {
  const identity = { oid: "00000000-0000-4000-a000-000000000001", tid: "00000000-0000-4000-a000-000000000002" };
  for (const tasks of [true, false]) {
    const suffix = tasks ? "tasks_v2" : "plans_v2";
    const spec = {
      ...template, op: tasks ? "tasks.planner.unifiedAssigned" : "tasks.planner.unifiedPlans",
      target: "users", scope: "Tasks.Read", path: "/users/{user-id}/planner/" + suffix,
      operationId: tasks ? "users.planner.ListTasks_v2" : "users.planner.ListPlans_v2",
      documentation: "planneruser-list-" + suffix, example: {}, args: {}, ids: {}, filter: undefined, ownPlanner: true,
      produces: { field: "id", kind: tasks ? "tasks.planner.unifiedTask" : "tasks.planner.unifiedPlan" },
      fields: { id: "id", displayName: "string", ...(tasks && { status: { nullable: "string" } as const }) },
    } as const;
    const contract = defineRead(spec);
    const step = contract.plan({}, identity);
    assert.equal(step.url.pathname, "/beta/users/" + identity.oid + "/planner/" + suffix);
    assert.deepEqual(Object.fromEntries(step.url.searchParams), { $select: Object.keys(spec.fields).join(","), $top: "5" });
    assert.equal(JSON.parse(contract.transport.preconditions).ownPlanner, true);
    assert.throws(() => contract.plan({ userId: identity.oid }, identity), { code: "invalid_arguments" });
    for (const account of [undefined, { oid: identity.oid }, { ...identity, oid: "../other" }]) {
      assert.throws(() => contract.plan({}, account), { code: "unavailable" });
    }
    for (const patch of [{ op: "tasks.mine" }, { ownPlanner: undefined }, { version: "v1.0" as const },
      { path: "/users/other/planner/" + suffix }, { fields: { ...spec.fields, body: "string" as const } },
      { operationId: "me.ListTasks" }, { scope: "User.Read.All" }, { skipSelect: true as const }]) {
      assert.throws(() => defineRead({ ...spec, ...patch }));
    }
  }
});

test("mail delta keeps update markers local to a single non-extending sealed series", async t => {
  const [folders] = mailDeltaSpecs();
  const spec = { ...folders, label: template.label, terms: "folders", source: "Outlook", description: "Changes", example: {} };
  const contract = defineRead(spec);
  assert.throws(() => defineRead({ ...spec, mailDelta: undefined }));
  assert.throws(() => defineRead({ ...spec, path: "/me/messages/delta" }));
  const url = "https://graph.microsoft.com/v1.0/me/mailFolders/delta";
  const next = url + "?$skiptoken=page";
  const delta = url + "?%24deltatoken=state";
  const row = { id: "secretId", displayName: "Inbox", parentFolderId: "secretParent" };
  const start = { value: [row], "@odata.nextLink": next };
  const finish = { value: [{ id: row.id, "@removed": { reason: "deleted" } }], "@odata.deltaLink": delta };
  const replies = [start, finish, { ...finish, value: [row] }, start];
  const { reader, grant, calls, store } = fixture(t, contract, () => Response.json(replies.shift()));
  const read = (key?: string) => reader.read(grant, folders.op, {}, key);
  const first = await read();
  const saved = JSON.parse((await store.get(grant.lineage, cursor))!);
  assert.match(String(first.items[0]?.marker), /^change_/);
  assert.doesNotMatch(JSON.stringify(first), /secret|skiptoken|deltatoken|series/);
  assert.ok(!JSON.stringify(first).includes(saved.series));
  assert.equal(first.cursor, cursor);
  for (const bad of [{ series: "arbitrary" }, { next: delta }, { next: next + "&other=1" }, { next: next.replace("me/", "users/other/") }]) {
    await store.put(grant.lineage, JSON.stringify({ ...saved, ...bad }));
    await assert.rejects(read(cursor), { code: "invalid_cursor" });
  }
  assert.equal(calls.length, 1);
  await store.put(grant.lineage, JSON.stringify(saved));
  const second = await read(first.cursor);
  assert.equal(second.deltaCursor, cursor);
  assert.equal(second.items[0]?.removed, true);
  const third = await read(second.deltaCursor);
  for (const page of [second, third]) {
    assert.equal(pageExpiry(page), pageExpiry(first));
    assert.equal(page.items[0]?.marker, first.items[0]?.marker);
  }
  assert.equal(calls[1]?.url, next);
  assert.equal(calls[2]?.url, delta);
  assert.notEqual((await read()).items[0]?.marker, first.items[0]?.marker);
  for (const call of calls) assert.equal(call.headers.get("Prefer"), "odata.maxpagesize=10");
  assert.deepEqual(Object.fromEntries(new URL(calls[0]!.url).searchParams), { $select: "id,displayName,parentFolderId" });
});

test("group metadata and rosters require membership policy even under unrelated operation and selector names", () => {
  const spec = { ...list, target: "groups", scope: "GroupMember.Read.All", path: "/groups/{list-id}" };
  for (const suffix of ["", "/members", "/owners", "/Members", "/owners/microsoft.graph.user"]) {
    assert.throws(() => defineRead({ ...spec, path: spec.path + suffix }));
  }
  assert.doesNotThrow(() => defineRead({ ...spec, path: spec.path + "/fixture" }));
});
