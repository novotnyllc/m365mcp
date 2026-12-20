import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { operations, rights } from "../src/mail.ts";
import { GraphError, MailReader, type CursorStore, type GraphGrant } from "../src/transport.ts";

const message = {
  id: "MSG=", conversationId: "TH+/==", subject: "Flight", from: "sender@example.test",
  receivedDateTime: "2026-01-01T00:00:00Z", isRead: false,
};
const folder = { id: "F=", displayName: "Tickets", childFolderCount: 2, unreadItemCount: 3 };
const wire = {
  ...message, from: { emailAddress: { address: message.from, name: "PRIVATE" }, extra: "PRIVATE" },
  body: { content: "details", contentType: "text", extra: "PRIVATE" }, bccRecipients: ["PRIVATE"],
};
const folderWire = { ...folder, parentFolderId: "PRIVATE" };
const summary = "id,conversationId,subject,from,receivedDateTime,isRead";
const metadata = "id,displayName,childFolderCount,unreadItemCount";
const cursorKey = "abcdefghijklmnopqrstuvwxyz";
const first = "https://graph.microsoft.com/v1.0/me/messages?$select=" + summary + "&$top=5";
const next = first + "&$skip=19";

function fixture(t: TestContext, respond: (request: Request) => Response | Promise<Response>) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const sql = {
    exec(query: string, ...args: (string | number)[]) { return db.prepare(query).all(...args); },
  };
  const calls: Request[] = [];
  const records = new Map<string, string>();
  const store: CursorStore = {
    async get(_, key) { return records.get(key); },
    async put(_, value, expires, recheck) {
      assert.ok(expires > Date.now() && expires <= Date.now() + 600_000);
      recheck();
      records.set(cursorKey, value);
      return cursorKey;
    },
  };
  let live = true;
  let dispatches = 0;
  let starting = false;
  const grant: GraphGrant = {
    identity: { tid: "tenant", oid: "subject" }, clientId: "client", lineage: "lineage",
    revision: 1, generation: 1, rev: "rev", policyVersion: "policy", rights,
    recheck() { if (!live) throw Error("revoked"); },
    async dispatch(id, prepare) {
      assert.equal(id, "mail.read");
      dispatches++;
      const start = prepare("synthetic");
      this.recheck();
      starting = true;
      const result = start();
      starting = false;
      const value = await result;
      this.recheck();
      return value;
    },
  };
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    assert.equal(starting, true, "fetch must start synchronously after recheck");
    calls.push(request);
    return respond(request);
  });
  const reader = new MailReader(() => store, sql);
  return { reader, grant, calls, records, store, sql, dispatches: () => dispatches, revoke() { live = false; } };
}

const examples = [
  { op: "mail.search", args: { query: "請求書 diciembre", limit: 3 }, path: "messages", params: { $search: '"請求書 diciembre"' } },
  { op: "mail.list", args: {}, path: "messages" },
  { op: "mail.unread", args: {}, path: "messages", params: { $filter: "isRead eq false" } },
  { op: "mail.thread", args: { id: message.conversationId }, path: "messages", params: { $filter: "conversationId eq 'TH+/=='" } },
  { op: "mail.get", args: { id: message.id }, path: "messages/MSG%3D", single: true },
  { op: "mail.folders", args: {}, path: "mailFolders", folders: true },
  { op: "mail.children", args: { id: folder.id }, path: "mailFolders/F%3D/childFolders", folders: true },
  { op: "mail.folderMessages", args: { id: folder.id }, path: "mailFolders/F%3D/messages" },
];

test("every operation has an allow and a deny fixture", () => {
  assert.deepEqual(examples.map(x => x.op).sort(), operations.map(x => x.op).sort());
});

for (const { op, args, path, params, single, folders } of examples) {
  test(op + " pins the request, projects only allowed fields and denies an inactive right", async t => {
    const { grant, reader, calls, dispatches } = fixture(t, () => Response.json(single ? wire : {
      value: [folders ? folderWire : wire], "@odata.context": "PRIVATE",
    }));
    const item = single ? { ...message, body: "details", truncated: false } : folders ? folder : message;
    for (const inactive of [[], [{ ...rights[0], revision: "stale" }], [{ ...rights[0], scopes: ["Mail.Send"] }]]) {
      await assert.rejects(reader.read({ ...grant, rights: inactive }, op, args), { code: "unavailable" });
    }
    await assert.rejects(reader.read(grant, op, { ...args, account: "other" }), { code: "invalid_arguments" });
    assert.equal(dispatches(), 0);
    assert.deepEqual(await reader.read(grant, op, args), { items: [item], complete: true });
    assert.equal(calls.length, 1);
    const [call] = calls;
    assert.ok(call);
    assert.equal(call.method, "GET");
    assert.equal(call.body, null);
    assert.equal(call.redirect, "manual");
    assert.equal(call.headers.get("authorization"), "Bearer synthetic");
    assert.equal(call.headers.get("prefer"), single ? 'outlook.body-content-type="text"' : null);
    const url = new URL(call.url);
    assert.equal(url.origin + url.pathname, "https://graph.microsoft.com/v1.0/me/" + path);
    assert.deepEqual(Object.fromEntries(url.searchParams), single ? { $select: summary + ",body" } : {
      $select: folders ? metadata : summary, $top: String(args.limit ?? 5), ...params,
    });
  });
}

test("unknown operations, selectors, path escapes and free-form queries fail before dispatch", async t => {
  const { grant, reader, dispatches } = fixture(t, () => Response.json({}));
  for (const op of ["mail.send", "graph", "mail.get.beta", "__proto__"]) {
    await assert.rejects(reader.read(grant, op, {}), { code: "unavailable" });
  }
  for (const id of ["", ".", "..", "m/f", "m\\f", "%2F", "%252F", "a?x", "a#x", "x' or true", "a".repeat(513)]) {
    await assert.rejects(reader.read(grant, "mail.get", { id }), { code: "invalid_arguments" });
  }
  for (const query of ["", " ", "a".repeat(129), '"&$expand=x', "from:someone", "q\nX", null]) {
    await assert.rejects(reader.read(grant, "mail.search", { query }), { code: "invalid_arguments" });
  }
  for (const args of [null, [], "x", { $select: "*" }, { version: "beta" }, { limit: 11 }, { limit: 0 },
    { limit: "1" }, { limit: 1.5 }, { limit: NaN }, { method: "POST" }, { path: "/users" }]) {
    await assert.rejects(reader.read(grant, "mail.list", args), { code: "invalid_arguments" });
  }
  assert.equal(dispatches(), 0);
});

test("paging binds the original grant, operation, canonical arguments and expiry before I/O", async t => {
  const { reader, grant, calls, dispatches, records } = fixture(t, request => Response.json(
    request.url === next ? { value: [wire] } : { value: [], "@odata.nextLink": next },
  ));
  const page = await reader.read(grant, "mail.list", {});
  assert.deepEqual(page, { complete: false, items: [], cursor: cursorKey });
  const raw = records.get(cursorKey);
  assert.ok(raw && raw.includes("graph.microsoft.com") && !raw.includes("synthetic"));
  for (const change of [{ lineage: "sibling" }, { generation: 2 }, { revision: 2 }, { rev: "sibling" },
    { clientId: "other" }, { policyVersion: "other" }, { identity: { ...grant.identity, tid: "sibling" } },
    { identity: { ...grant.identity, oid: "sibling" } }]) {
    await assert.rejects(reader.read({ ...grant, ...change }, "mail.list", {}, page.cursor), { code: "invalid_cursor" });
  }
  await assert.rejects(reader.read(grant, "mail.unread", {}, page.cursor), { code: "invalid_cursor" });
  await assert.rejects(reader.read(grant, "mail.list", { limit: 6 }, page.cursor), { code: "invalid_cursor" });
  await assert.rejects(reader.read(grant, "mail.get", { id: "x" }, page.cursor), { code: "invalid_cursor" });
  const record = JSON.parse(raw);
  for (const change of [{ expiresAt: Date.now() - 1 }, { binding: "old" }, { next: next.replace("v1.0", "beta") }]) {
    records.set(cursorKey, JSON.stringify({ ...record, ...change }));
    await assert.rejects(reader.read(grant, "mail.list", {}, page.cursor), { code: "invalid_cursor" });
  }
  assert.equal(dispatches(), 1);
  records.set(cursorKey, raw);
  assert.deepEqual(await reader.read(grant, "mail.list", {}, page.cursor), { items: [message], complete: true });
  assert.equal(calls[1]?.url, next);
});

test("unsafe provider links cannot reach the store or a second request", async t => {
  let link: unknown;
  const { reader, grant, calls, records } = fixture(t, () => Response.json({ value: [], "@odata.nextLink": link }));
  for (link of [null, 42, first, "/me/messages", next.replace("https", "http"), next.replace("v1.0", "beta"),
    next.replace(".com", ".com.evil.test"), next.replace(".com", ".com@evil.test"), next.replace(".com", ".com:443"),
    next.replace("/me", "/users/subject"), next.replace("/me", "/evil/../me"), next.replace("/me", "/evil/%2e%2e/me"),
    next.replace("/me", "/me%2F"), next.replace("messages", "messages/MSG"), next.replace("top=5", "top=10"),
    next.replace("id,", "body,"), next.replace("$skip=19", "$skip=-1"), next + "&$expand=attachments", next + "#",
    next + "&%24skip=10", next + "&$skiptoken=t", next + "&$top=5", next + "&$filter=isRead", next + "%0a"]) {
    await assert.rejects(reader.read(grant, "mail.list", {}), { code: "provider_error" });
  }
  assert.equal(records.size, 0);
  assert.ok(calls.every(call => new URL(call.url).pathname === "/v1.0/me/messages"));
});

test("provider redirects, oversized payloads and malformed JSON are never relayed or retried", async t => {
  let response: Response;
  const { reader, grant, calls } = fixture(t, () => response);
  const failures = [
    Response.redirect("https://foreign.test/PRIVATE"), Response.json({ error: "PRIVATE" }, { status: 401 }),
    Response.json({ error: "PRIVATE" }, { status: 404 }), new Response('{"value":[]}'),
    new Response('{"value":[],"value":[]}', { headers: { "Content-Type": "application/json" } }),
    Response.json({ value: "PRIVATE" }), Response.json({ value: [{ ...wire, from: { emailAddress: "PRIVATE" } }] }),
    Response.json({ value: [{ ...wire, isRead: 1 }] }), Response.json({ value: Array(6).fill(wire) }),
    Response.json({ value: [{ ...wire, subject: "x".repeat(20_000) }] }), Response.json({ value: [], more: "x".repeat(1_048_576) }),
  ];
  for (response of failures) {
    await assert.rejects(reader.read(grant, "mail.list", {}), error =>
      error instanceof GraphError && ["provider_error", "too_large"].includes(error.code) && !String(error).includes("PRIVATE"));
  }
  assert.equal(calls.length, failures.length);
  response = Response.json({ value: [folderWire] });
  assert.equal((await reader.read(grant, "mail.folders", {})).items.length, 1);
});

test("detail returns bounded plain text without splitting a surrogate pair", async t => {
  let detail = { ...wire, body: { ...wire.body, content: "a".repeat(4095) + "🙂" } };
  const { reader, grant } = fixture(t, () => Response.json(detail));
  const page = await reader.read(grant, "mail.get", { id: message.id });
  assert.deepEqual(page.items[0], { ...message, body: "a".repeat(4095), truncated: true });
  detail = { ...detail, body: { ...detail.body, contentType: "html" } };
  await assert.rejects(reader.read(grant, "mail.get", { id: message.id }), { code: "provider_error" });
});
