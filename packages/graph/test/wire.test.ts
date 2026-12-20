import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { operations, rights } from "../src/mail.ts";
import { GraphError, MailReader, pageExpiry, type CursorStore, type GraphGrant } from "../src/transport.ts";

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

test("mail.read revision 1 grants only the eight reviewed operations with allow and deny fixtures", () => {
  assert.equal(rights[0].id, "mail.read");
  assert.equal(rights[0].revision, "1");
  assert.deepEqual(rights[0].scopes, ["Mail.Read"]);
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
    assert.ok(!url.search.includes("+"));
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
  for (const query of ["", " ", "---", "a".repeat(129), '"&$expand=x', "from:someone", "q\nX", null]) {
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

test("withdrawal during I/O suppresses the result and prevents the next dispatch", async t => {
  const started = Promise.withResolvers<void>();
  const release = Promise.withResolvers<Response>();
  const { reader, grant, calls, revoke, records } = fixture(t, () => {
    started.resolve();
    return release.promise;
  });
  const pending = reader.read(grant, "mail.list", {});
  await started.promise;
  revoke();
  release.resolve(Response.json({ value: [wire], "@odata.nextLink": next }));
  await assert.rejects(pending, /revoked/);
  await assert.rejects(reader.read(grant, "mail.list", {}), /revoked/);
  assert.equal(calls.length, 1);
  assert.equal(records.size, 0);
});

test("the cursor store rechecks after any asynchronous work before sealing", async t => {
  const { reader, grant, store, revoke, records } = fixture(t, () => Response.json({ value: [], "@odata.nextLink": next }));
  const put = store.put;
  store.put = async (...args) => {
    revoke();
    return put(...args);
  };
  await assert.rejects(reader.read(grant, "mail.list", {}), /revoked/);
  assert.equal(records.size, 0);
});

test("all grants share four in-flight slots per mailbox, withdrawal cancels only that lineage", async t => {
  const release = Promise.withResolvers<Response>();
  const started = Promise.withResolvers<void>();
  let active = 0;
  const { reader, grant, calls } = fixture(t, async request => {
    if (++active === 4) started.resolve();
    await release.promise;
    if (request.signal.aborted) throw Error("PRIVATE");
    return Response.json({ value: [] });
  });
  const sibling = { ...grant, lineage: "sibling" };
  const own = reader.read(grant, "mail.list", {});
  const others = Array.from({ length: 3 }, () => reader.read(sibling, "mail.list", {}));
  await started.promise;
  await assert.rejects(reader.read(sibling, "mail.list", {}), { code: "throttled" });
  assert.equal(calls.length, 4);
  reader.invalidate(grant.lineage);
  assert.equal(calls.filter(call => call.signal.aborted).length, 1);
  release.resolve(Response.json({}));
  await assert.rejects(own, { code: "provider_error" });
  await Promise.all(others);
  assert.equal((await reader.read(sibling, "mail.list", {})).complete, true);
});

test("the ten-minute mailbox counter survives a restart and expires without retaining identity", async t => {
  t.mock.timers.enable({ apis: ["Date"], now: 1_800_000_000_000 });
  const { reader, grant, store, sql, calls } = fixture(t, () => Response.json({ value: [] }));
  await reader.read(grant, "mail.list", {});
  sql.exec("UPDATE mail_quota SET requests = 9999");
  t.mock.timers.tick(599_999);
  await reader.read(grant, "mail.list", {});
  const restarted = new MailReader(() => store, sql);
  await assert.rejects(restarted.read({ ...grant, lineage: "sibling" }, "mail.list", {}), { code: "throttled" });
  assert.equal(calls.length, 2);
  await restarted.read({ ...grant, identity: { ...grant.identity, oid: "another" } }, "mail.list", {});
  t.mock.timers.tick(60_001);
  await restarted.read(grant, "mail.list", {});
  const rows = sql.exec("SELECT * FROM mail_quota");
  assert.doesNotMatch(JSON.stringify(rows), /tenant|subject|synthetic|another/);
  assert.ok(rows.every(row => row.requests === 1));
  assert.equal(calls.length, 4);
});

test("a long Retry-After on a later page blocks the mailbox across restart without losing page state", async t => {
  t.mock.timers.enable({ apis: ["Date"], now: 1_800_000_000_000 });
  let throttled = true;
  const { reader, grant, store, sql, calls } = fixture(t, request => {
    if (request.url !== next) return Response.json({ value: [wire], "@odata.nextLink": next });
    if (throttled) return new Response("PRIVATE", { status: 429, headers: { "Retry-After": "90" } });
    return Response.json({ value: [] });
  });
  const page = await reader.read(grant, "mail.list", {});
  assert.equal(page.complete, false);
  await assert.rejects(reader.read(grant, "mail.list", {}, page.cursor), { code: "throttled", retryAfterSeconds: 90 });
  const restarted = new MailReader(() => store, sql);
  await assert.rejects(restarted.read({ ...grant, lineage: "other" }, "mail.list", {}), { code: "throttled" });
  assert.equal(calls.length, 2);
  throttled = false;
  t.mock.timers.tick(90_000);
  assert.equal((await restarted.read(grant, "mail.list", {}, page.cursor)).complete, true);
});

test("transient read retries re-enter dispatch with the same typed request and a finite budget", async t => {
  t.mock.timers.enable({ apis: ["Date"], now: 1_800_000_000_000 });
  const delays: number[] = [];
  t.mock.method(globalThis, "setTimeout", (wake: () => void, delay: number) => {
    delays.push(delay);
    t.mock.timers.tick(delays.length === 1 ? delay - 1 : delay);
    wake();
  });
  const { reader, grant, calls, dispatches } = fixture(t, () => new Response(null, { status: 503 }));
  await assert.rejects(reader.read(grant, "mail.list", {}), { code: "throttled" });
  assert.deepEqual(delays, [250, 1, 500]);
  assert.equal(dispatches(), 3);
  assert.equal(calls.length, 3);
  assert.equal(new Set(calls.map(call => call.url)).size, 1);
});

test("a continuation expiring during renewal cannot reach Graph", async t => {
  t.mock.timers.enable({ apis: ["Date"], now: 1_800_000_000_000 });
  const { reader, grant, calls } = fixture(t, () => Response.json({ value: [], "@odata.nextLink": next }));
  const page = await reader.read(grant, "mail.list", {});
  const renewing: GraphGrant = {
    ...grant,
    async dispatch(id, prepare) {
      t.mock.timers.tick(600_000);
      return grant.dispatch(id, prepare);
    },
  };
  await assert.rejects(reader.read(renewing, "mail.list", {}, page.cursor), { code: "invalid_cursor" });
  assert.equal(calls.length, 1);
});

test("a matching search continuation preserves its query and reports the provider cap", async t => {
  const { reader, grant, calls, records } = fixture(t, request => Response.json({
    value: [wire], "@odata.nextLink": request.url.includes("$skiptoken") ? undefined : request.url + "&$skiptoken=opaque%3D",
  }));
  const args = { query: "line item", limit: 1 };
  const page = await reader.read(grant, "mail.search", args);
  await assert.rejects(reader.read(grant, "mail.search", { ...args, query: "other" }, page.cursor), { code: "invalid_cursor" });
  const raw = records.get(cursorKey);
  assert.ok(raw);
  records.set(cursorKey, JSON.stringify({ ...JSON.parse(raw), seen: 999 }));
  const last = await reader.read(grant, "mail.search", { limit: 1, query: "line item" }, page.cursor);
  assert.deepEqual(last, { items: [message], complete: false });
  assert.equal(calls.length, 2);
  assert.equal(calls[1]?.url, calls[0]?.url + "&$skiptoken=opaque%3D");
});

test("wrong message, conversation and read status are rejected even on the correct route", async t => {
  const { reader, grant } = fixture(t, request => Response.json(
    request.url.includes("/messages/") ? wire : { value: [{ ...wire, isRead: true }] },
  ));
  await assert.rejects(reader.read(grant, "mail.get", { id: "other" }), { code: "provider_error" });
  await assert.rejects(reader.read(grant, "mail.thread", { id: "other" }), { code: "provider_error" });
  await assert.rejects(reader.read(grant, "mail.unread", {}), { code: "provider_error" });
});

test("idle mailbox counters expire after withdrawal even without another read", async t => {
  t.mock.timers.enable({ apis: ["Date"], now: 1_800_000_000_000 });
  const { reader, grant, sql, store } = fixture(t, () => Response.json({ value: [] }));
  assert.equal(reader.nextExpiry(), null);
  const due = Date.now() + 660_000;
  await reader.read(grant, "mail.list", {});
  await reader.read({ ...grant, lineage: "sibling" }, "mail.list", {});
  reader.invalidate(grant.lineage);
  assert.equal(reader.nextExpiry(), due);
  reader.expire(due - 1);
  assert.equal(sql.exec("SELECT requests FROM mail_quota")[0]?.requests, 2);
  reader.expire(due);
  assert.equal(sql.exec("SELECT * FROM mail_quota").length, 0);
  assert.equal(new MailReader(() => store, sql).nextExpiry(), null);
});

test("cleanup groups long backoffs by minute and preserves shared limits across restart", async t => {
  t.mock.timers.enable({ apis: ["Date"], now: 1_800_000_000_000 });
  let seconds = 661;
  const { reader, grant, sql, store, calls } = fixture(t, () =>
    new Response(null, { status: 429, headers: { "Retry-After": String(seconds++) } }));
  for (let i = 0; i < 10; i++) {
    const identity = { ...grant.identity, oid: String(i) };
    await assert.rejects(reader.read({ ...grant, identity }, "mail.list", {}), { code: "throttled" });
  }
  const due = Date.now() + 720_000;
  assert.equal(reader.nextExpiry(), due);
  t.mock.timers.tick(660_000);
  reader.expire(Date.now());
  const restarted = new MailReader(() => store, sql);
  assert.equal(restarted.nextExpiry(), due);
  await assert.rejects(restarted.read({ ...grant, lineage: "other", identity: { ...grant.identity, oid: "0" } },
    "mail.list", {}), { code: "throttled", retryAfterSeconds: 1 });
  assert.equal(calls.length, 10);
  t.mock.timers.tick(60_000);
  restarted.expire(Date.now());
  assert.equal(sql.exec("SELECT * FROM mail_quota").length, 0);
  assert.equal(restarted.nextExpiry(), null);
});

test("expired in-flight continuations cannot release even a final page or issue a fresh cursor", async t => {
  let now = Date.now();
  t.mock.method(Date, "now", () => now);
  const deadline = now + 600_000;
  const delayed = Promise.withResolvers<Response>();
  const started = Promise.withResolvers<void>();
  const { reader, grant, records } = fixture(t, request => {
    if (request.url !== next) return Response.json({ value: [], "@odata.nextLink": next });
    started.resolve();
    return delayed.promise;
  });
  const page = await reader.read(grant, "mail.list", {});
  assert.equal(pageExpiry(page), deadline);
  assert.equal(pageExpiry(structuredClone(page)), Infinity);
  const original = records.get(cursorKey);
  now = deadline - 100;
  const pending = reader.read(grant, "mail.list", {}, page.cursor);
  await started.promise;
  now = deadline;
  delayed.resolve(Response.json({ value: [wire] }));
  await assert.rejects(pending, { code: "invalid_cursor" });
  assert.equal(records.get(cursorKey), original);
});

test("a retry cannot cross the inbound cursor deadline", async t => {
  let now = Date.now();
  t.mock.method(Date, "now", () => now);
  const { reader, grant, calls } = fixture(t, request => request.url === next ?
    new Response(null, { status: 429, headers: { "Retry-After": "1" } }) :
    Response.json({ value: [], "@odata.nextLink": next }));
  const page = await reader.read(grant, "mail.list", {});
  now += 599_900;
  await assert.rejects(reader.read(grant, "mail.list", {}, page.cursor), { code: "invalid_cursor" });
  assert.equal(calls.length, 2);
});
