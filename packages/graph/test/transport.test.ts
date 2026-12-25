import assert from "node:assert/strict";
import test, { type TestContext } from "node:test";
import { abilities } from "../src/abilities.ts";
import { graphDownload, graphRequest, type GraphGrant } from "../src/transport.ts";

const path = "/v1.0/me/messages";
const origin = "https://graph.microsoft.com";
const token = "synthetic.delegated.credential";
const invalid = { code: "invalid_arguments" };
const readonly = { readOnly: true };

function fixture(t: TestContext, respond: () => Response = () => Response.json({})) {
  const requests: Request[] = [];
  let dispatches = 0, live = true, ready = false;
  const grant: GraphGrant = {
    abilities,
    async dispatch(prepare) {
      dispatches++;
      const start = prepare(token);
      if (!live) throw Error("revoked");
      ready = true;
      const running = start();
      ready = false;
      const result = await running;
      if (!live) throw Error("revoked");
      return result;
    },
  };
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    assert.ok(ready);
    assert.equal(request.headers.get("authorization"), "Bearer " + token);
    assert.equal(request.redirect, "manual");
    assert.equal(new URL(request.url).origin, origin);
    requests.push(request);
    return respond();
  });
  return { grant, requests, revoke() { live = false; }, get calls() { return dispatches; } };
}

test("delegated native GET preserves query semantics and opaque Graph page links with one fetch per request", async t => {
  const next = origin + path + "?%24skiptoken=opaque%2B%3D%26%24filter%3D&custom=raw+text";
  const page = { "@odata.nextLink": next, value: [{ id: "native-id", subject: "📚" }] };
  const f = fixture(t, () => Response.json(page));
  const first = await graphRequest(f.grant, { path, query: { $search: '"Project review"', $top: 2, $count: true },
    headers: { Prefer: 'outlook.body-content-type="text"', ConsistencyLevel: "eventual" } }, undefined, readonly);
  assert.deepEqual(first.body, page);
  assert.equal(f.requests.length, 1);
  const url = new URL(f.requests[0]!.url);
  assert.deepEqual(Object.fromEntries(url.searchParams), { $search: '"Project review"', $top: "2", $count: "true" });
  assert.equal(f.requests[0]!.headers.get("prefer"), 'outlook.body-content-type="text"');
  await graphRequest(f.grant, { path: next });
  assert.equal(f.requests[1]!.url, next);
});

test("writes including send invoke the grant once without a per-operation permission list or automatic retry", async t => {
  const f = fixture(t, () => new Response(null, { status: 202 }));
  const body = { message: { subject: "Test", body: { content: "Offline" } }, saveToSentItems: false };
  const result = await graphRequest(f.grant, { method: "POST", path: "/v1.0/me/sendMail", body });
  assert.deepEqual(result, { status: 202, headers: {}, body: null });
  assert.equal(f.calls, 1);
  assert.equal(f.requests.length, 1);
  const req = f.requests[0]!;
  assert.equal(req.method, "POST");
  assert.equal(req.headers.get("content-type"), "application/json");
  assert.deepEqual(await req.json(), body);
});

test("Graph evaluates consent and returns native 403 and throttling responses even outside discovery", async t => {
  const error = { error: { code: "Forbidden", message: "No access" } };
  let status = 403;
  const f = fixture(t, () => Response.json(error, { status, headers: {
    "www-authenticate": token, "set-cookie": token, "retry-after": "1", "request-id": "trace",
  } }));
  for (status of [403, 429, 503]) {
    const response = await graphRequest(f.grant, { method: "PATCH", path: "/beta/someResource/folder",
      body: { hello: "world" }, headers: { "If-Match": '"item-tag"' } });
    assert.deepEqual(response, { status, body: error, headers: {
      "content-type": "application/json", "request-id": "trace", "retry-after": "1",
    } });
  }
  assert.equal(f.calls, 3);
  assert.equal(f.requests.length, 3);
});

test("UTF-8 uploads and text, link and empty results retain the native HTTP status", async t => {
  let response = new Response("text");
  const f = fixture(t, () => response);
  const put = await graphRequest(f.grant, { method: "PUT", path: "/beta/me/drive/root:/Test%20report.txt:/content",
    headers: { "Content-Type": "text/plain" }, body: "héllo" });
  assert.equal(put.body, "text");
  assert.equal(await f.requests[0]!.text(), "héllo");
  response = new Response(new Uint8Array([255, 1, 2]), { status: 206, headers: { "content-type": "image/jpeg" } });
  assert.deepEqual(await graphRequest(f.grant, { path: "/v1.0/me/photo/$value" }), {
    status: 206, headers: { "content-type": "image/jpeg" }, body: null, download: { file: true, size: undefined } });
  response = new Response(null, { status: 204 });
  assert.equal((await graphRequest(f.grant, { method: "DELETE", path: path + "/id" })).body, null);
});

test("alternate origins, ambiguous paths, query overrides and injected headers fail before dispatch", async t => {
  const f = fixture(t);
  for (const value of [undefined, null, {}, [], "bad", ...[
    "//other.test/v1.0/me", "http://graph.microsoft.com/v1.0/me", origin + ".evil.test" + path,
    origin + "@other.test" + path, "https://acct@graph.microsoft.com" + path, origin + ":443" + path,
    "/me", "/v1.0/", "/beta//other.test", "/v1.0/../beta/me", "/v1.0/me/%2E%2e/photos",
    "/v1.0/me\\bad", "/v1.0/%", "/v1.0/me\n", "/v1.0/me#fragment", path + "?%61ccess_token=secret",
  ].map(path => ({ path })), { path, extra: true }, { path, body: {} }, { path, method: "TRACE" },
  { path, query: { foo: {} } }, { path, query: { $top: Infinity } }, { path: path + "?a=1", query: { a: 2 } },
  { path, headers: { "Prefer": "abc\r\nAuthorization: bad" } }, { path, headers: { Prefer: "one", prefer: "two" } },
  ...["Authorization", "HOST", "proxy-Authorization", "cookie", "X-HTTP-Method-Override", "connection"].map(
    key => ({ path, headers: { [key]: "override" } })),
  ]) await assert.rejects(graphRequest(f.grant, value), invalid);
  assert.equal(f.calls, 0);
});

test("read-only requests reject writes, bodies, tunneling and sharing redemption", async t => {
  const f = fixture(t);
  for (const input of [{ path, body: null }, { path: "/v1.0/$batch" }, { path, query: { _method: "DELETE" } },
    { path, headers: { Prefer: "respond-async, redeemSharingLinkIfNecessary" } },
    ...["PUT", "DELETE", "PATCH", "POST"].map(method => ({ method, path }))]) {
    await assert.rejects(graphRequest(f.grant, input, undefined, readonly), invalid);
  }
  assert.equal(f.calls, 0);
});

test("batches permit relative service routes and safe headers only", async t => {
  const f = fixture(t);
  const request = (part: unknown) => graphRequest(f.grant, { path: "/beta/$batch", method: "POST", body: { requests: [part] } });
  const part = { id: "a", method: "GET", url: "/me" };
  for (const patch of [{ headers: { Authorization: "bad" } }, { url: "//evil.test" }, { url: "https://evil.test" },
    { url: "/$batch" }, { url: "/../users" }, { URL: "/subscriptions" }, { METHOD: "POST" }]) await assert.rejects(request({ ...part, ...patch }), invalid);
  assert.equal(f.calls, 0);
  await request(part);
  assert.equal(f.calls, 1);
});

test("redirects never forward the credential, disclose Location or return the redirect body", async t => {
  const f = fixture(t, () => new Response("private", { status: 302, headers: { location: "https://other.test/secret" } }));
  const result = await graphRequest(f.grant, { path });
  assert.equal(result.status, 302);
  assert.doesNotMatch(JSON.stringify(result), /private|secret/);
  assert.equal(f.requests.length, 1);
});

test("bearer echo, duplicate JSON and fetch failures remain opaque with no retry", async t => {
  let response: Response | undefined;
  const f = fixture(t, () => { if (!response) throw Error("unexpected " + token); return response; });
  for (response of [undefined, Response.json({ value: token }), new Response(token, { headers: { "content-type": "text/plain" } }),
    new Response('{"a":1,"a":2}', { headers: { "content-type": "application/json" } }),
    new Response("secret", { headers: { etag: token, "content-type": "text/plain" } })]) {
    await assert.rejects(graphRequest(f.grant, { path, method: "POST" }), { message: "provider_error" });
  }
  assert.equal(f.requests.length, 5);
});

test("oversized inputs and streaming outputs fail without truncating or replaying a write", async t => {
  let cancelled = false;
  const f = fixture(t, () => new Response(new ReadableStream({
    pull(c) { c.enqueue(new Uint8Array(24 * 1024)); },
    cancel() { cancelled = true; },
  })));
  await assert.rejects(graphRequest(f.grant, { path, method: "POST", body: "🪴".repeat(65536) }), { code: "too_large" });
  assert.equal(f.calls, 0);
  await assert.rejects(graphRequest(f.grant, { path, method: "POST" }), { code: "too_large", accepted: true });
  assert.equal(f.requests.length, 1);
  assert.ok(cancelled);
});

test("abort and revoked grants stop dispatch or release", async t => {
  const abort = new AbortController();
  const f = fixture(t, () => { f.revoke(); return Response.json({ value: "must not release" }); });
  abort.abort();
  await assert.rejects(graphRequest(f.grant, { path }, abort.signal), { code: "timeout" });
  assert.equal(f.calls, 0);
  await assert.rejects(graphRequest(f.grant, { path }), /revoked/);
  await assert.rejects(graphRequest(f.grant, { path }), /revoked/);
  assert.equal(f.requests.length, 1);
});

test("a successful read returns a link only for files, large results and explicit requests", async t => {
  const type = (value: string, extra = {}) => ({ headers: { "content-type": value, ...extra } });
  const big = "x".repeat(600 * 1024);
  let response: Response;
  const f = fixture(t, () => response);
  const get = async (next: Response, input = {}, link = false) => {
    response = next;
    return graphRequest(f.grant, { path, ...input }, undefined, { link });
  };
  assert.equal((await get(Response.json({ a: 1 }))).download, undefined);
  assert.equal(f.requests.at(-1)!.headers.get("accept-encoding"), "identity");
  assert.deepEqual((await get(Response.json({ a: 1 }), {}, true)).download, { file: false, size: undefined });
  for (const large of [Response.json({ big }), new Response(big, type("text/plain")),
    // Fits as raw text and exceeds the limit once it is escaped.
    new Response('"'.repeat(300 * 1024), type("text/plain"))]) {
    const result = await get(large);
    assert.equal(result.body, null);
    assert.equal(result.download?.file, false);
  }
  const pdf = await get(new Response("pdf", type("application/pdf", { "content-length": "3" })));
  assert.deepEqual(pdf.download, { file: true, size: 3 });
  const encoded = await get(new Response("pdf", type("application/pdf", { "content-length": "3", "content-encoding": "gzip" })));
  assert.deepEqual(encoded.download, { file: true, size: undefined });
  const text = await get(new Response("note", type("text/plain")), { path: path + "/id/attachments/a/%24value" });
  assert.equal(text.download?.file, true);
  const live = await get(new Response("[]", type("application/json", { "content-length": "2" })), {}, true);
  assert.deepEqual(live.download, { file: false, size: undefined });
  assert.equal((await get(new Response(null, type("application/pdf")))).download, undefined);
  const missing = await get(new Response("<binary>", { status: 404, ...type("application/octet-stream") }));
  assert.deepEqual([missing.status, missing.body, missing.download], [404, null, undefined]);
  await assert.rejects(get(new Response(big, { status: 500, ...type("text/plain") })), { code: "too_large" });
  await assert.rejects(get(new Response("pdf", type("application/pdf")), { method: "POST" }), { code: "too_large", accepted: true });
  for (const broken of [new Response("{", type("application/json")), new Response(new ReadableStream({ pull(c) { c.error(Error("lost")); } }), type("application/pdf"))]) {
    await assert.rejects(get(broken, { method: "POST" }), { code: "provider_error", accepted: true });
  }
  await assert.rejects(get(new Response("{", { status: 400, ...type("application/json") }), { method: "POST" }), { accepted: false });
  const calls = f.calls;
  await assert.rejects(get(Response.json({}), { method: "POST" }, true), invalid);
  await assert.rejects(graphDownload(f.grant, { path, method: "DELETE" }), invalid);
  assert.equal(f.calls, calls);
});

test("a download refuses failures and redirects, and stops when the connection ends", async t => {
  let response: Response;
  const f = fixture(t, () => response);
  for (const status of [404, 302, 206]) {
    response = new Response("private", { status });
    await assert.rejects(graphDownload(f.grant, { path }), { code: "provider_error" });
    assert.ok(f.requests.at(-1)!.signal.aborted);
  }
  response = new Response("file");
  assert.equal(await new Response(await graphDownload(f.grant, { path })).text(), "file");
  assert.ok(!f.requests.at(-1)!.signal.aborted);
  await graphDownload(f.grant, { path, headers: { Range: "bytes=0-1", Prefer: "redeemSharingLink" } }).catch(() => {});
  assert.deepEqual(["range", "prefer"].map(name => f.requests.at(-1)!.headers.get(name)), [null, null]);
  for (const changed of [new Response("longer", { headers: { "content-length": "6" } }), new Response(null, { status: 204 })]) {
    response = changed;
    await assert.rejects(graphDownload(f.grant, { path }, 4), { code: "provider_error" });
  }
  const client = new AbortController();
  response = new Response("file");
  await graphDownload(f.grant, { path }, undefined, client.signal);
  client.abort();
  assert.ok(f.requests.at(-1)!.signal.aborted);
  f.revoke();
  await assert.rejects(graphDownload(f.grant, { path }), /revoked/);
});

test("a download stops before any part of a returned credential, wherever the parts divide", async t => {
  let parts: string[];
  const f = fixture(t, () => new Response(new ReadableStream({ start(c) {
    for (const part of parts) c.enqueue(new TextEncoder().encode(part));
    c.close();
  } })));
  const read = async () => {
    let text = "";
    try {
      for await (const part of (await graphDownload(f.grant, { path }))!.pipeThrough(new TextDecoderStream())) text += part;
      return { text };
    } catch (error) { return { text, error }; }
  };
  for (const cut of [0, 1, 12, token.length - 1]) {
    parts = ["before " + token.slice(0, cut), token.slice(cut) + " after"];
    const { text, error } = await read();
    assert.ok(error);
    assert.ok("before ".startsWith(text));
  }
  parts = [...token];
  const { text, error } = await read();
  assert.equal(text, "");
  assert.ok(error);
  parts = ["file " + token.slice(0, -1), "", "x", token.slice(1), token.slice(0, 5)];
  assert.deepEqual(await read(), { text: parts.join("") });
});

test("subscriptions can be read but never created or changed, directly or in a batch", async t => {
  const f = fixture(t);
  const blocked = { code: "subscriptions_blocked" };
  for (const target of ["/subscriptions", "/subscriptions/", "/Subscriptions/id", "/%73ubscriptions", "/subscriptions('id')",
    "/subscriptions/id/reauthorize", "/subscriptions?$select=id", "/subscriptions%20", "/subscriptions;x", "/v1.0/subscriptions",
    "/me/drive/root/subscriptions", "/drives/d/root/subscriptions/id", "/me/drive/root:/Reports/a.txt:/subscriptions",
    "/me/drive/root//subscriptions", "/%2Fsubscriptions", "/sites/s/lists/l/subscriptions", "/drives/d/list/subscriptions/id/reauthorize",
    "/me/drive/items('1')/subscriptions", "/shares/s/driveItem/subscriptions", "/me/newResource/subscriptions",
    "/sites/s/lists/Names/subscriptions", "/sites/s/lists//Tables/subscriptions"]) {
    for (const method of ["POST", "PUT", "PATCH", "DELETE"]) {
      for (const version of ["/v1.0", "/beta"]) {
        await assert.rejects(graphRequest(f.grant, { path: version + target, method }), blocked, method + target);
        await assert.rejects(graphRequest(f.grant, { path: version + "/$batch", method: "POST",
          body: { requests: [{ id: "a", method: "GET", url: "/me" }, { id: "b", method, url: target }] } }), blocked);
      }
    }
  }
  assert.equal(f.calls, 0);
  await graphRequest(f.grant, { path: "/v1.0/subscriptions" });
  await graphRequest(f.grant, { path: "/v1.0/subscriptionsReport", method: "POST" });
  await graphRequest(f.grant, { path: "/v1.0/me/drive/root:/subscriptions/report.txt:/content", method: "PUT",
    headers: { "Content-Type": "text/plain" }, body: "x" });
  // Ordinary names that happen to match.
  for (const name of ["/me/drive/items/1/workbook/worksheets('Subscriptions')/range", "/sites/s/lists/1/items",
    "/me/drive/items/1/children/subscriptions.txt/content", "/users/subscriptions@example.com/messages"]) {
    await graphRequest(f.grant, { path: "/v1.0" + name, method: "POST" });
  }
  assert.equal(f.calls, 7);
});

const blocked = { code: "subscriptions_blocked" };
// Sends one request alone and as the second step of a batch.
const both = (f: ReturnType<typeof fixture>, part: { method: string; path: string; body?: unknown; headers?: object }) => {
  const { path: url, ...rest } = part;
  return [{ ...part, path: "/v1.0" + url }, { path: "/beta/$batch", method: "POST",
    body: { requests: [{ id: "a", method: "GET", url: "/me" }, { id: "b", url, ...rest }] } }].map(input => () => graphRequest(f.grant, input));
};

test("a subscription is refused however its address is encoded or punctuated, alone and in a batch", async t => {
  const f = fixture(t);
  for (const path of [
    // Encoded more than once.
    "/%2573ubscriptions", "/%252573ubscriptions", "/%25%37%33ubscriptions", "/x%252Fsubscriptions", "/me/%25FF%252F%2573ubscriptions", "/subscriptions%252Fid", "/%2525252573ubscriptions",
    // Colons outside a file path, and a file path that ends just before the name.
    "/me:/subscriptions", "/users/x:/subscriptions/id", "/x:/subscriptions:/y", "/root:subscriptions", "/me/drive/root:/a.txt:subscriptions", "/me/drive/root:/a%253A/subscriptions",
    "/x%253A/subscriptions", "/me/drive/root:/a:/b:/subscriptions", "/me/events:/subscriptions", "/drivesx:/subscriptions",
    // Punctuation and spaces around the name.
    "/subscriptions.", "/subscriptions..", "/subscriptions./id", "/subscriptions;v=1/id", "/subscriptions;", "/subscriptions()", "/subscriptions(id='x')", "/subscriptions/$ref", "/subscriptions,", "/subscriptions'",
    "/subscriptions:", "/subscriptions::$DATA", "/subscriptions%3Fa", "/subscriptions%23a", "/subscriptions%25", "/subscriptions%2500", "/subscriptions%E2%80%8B", "/subscriptions%20.", "/%20subscriptions", "/%E2%80%8Bsubscriptions",
    "/microsoft.graph.subscriptions", "/v1.0/subscriptions", "/beta/subscriptions", "/%252473/subscriptions",
    // A file path that no colon closes.
    "/sites/S/lists/L:/subscriptions", "/me/messages/drive:/subscriptions", "/users/drive:/subscriptions", "/sites:/subscriptions", "/me/drive/root:/subscriptions", "/me/drive/root:/subscriptions/2026.xlsx",
    // Fullwidth letters, a soft hyphen, a zero-width space and a combining mark.
    "/%EF%BD%93ubscriptions", "/ｓｕｂｓｃｒｉｐｔｉｏｎｓ/id", "/sub%C2%ADscriptions", "/sub%E2%80%8Bscriptions", "/sub%25E2%2580%258Bscriptions", "/subscriptions%CC%81",
    // Dotless i, and invisible characters of other categories.
    "/subscr%C4%B1ptions", "/sub%EF%B8%8Fscriptions", "/sub%CD%8Fscriptions", "/sub%E1%85%9Fscriptions", "/sub%E3%85%A4scriptions", "/sub%F3%A0%84%80scriptions", "/sub%EF%BF%B9scriptions",
    // A closed path after something that is no drive item.
    "/sites/S/lists/L:/subscriptions:", "/sites/S/lists/L:/subscriptions/id:", "/drives/D/root:/a:/drives:/subscriptions:", "/drives/D/root/x:/subscriptions:/y",
    // The same without a drive, site or share before it.
    "/me/messages/root:/subscriptions:", "/root:/subscriptions:", "/items/I:/subscriptions:", "/items('I'):/subscriptions:", "/special/approot:/subscriptions:", "/driveItem:/subscriptions:", "/me/todo/lists/L/tasks/T/driveItem:/subscriptions:",
    // Lookalike colons do not make a file path.
    "/me/drive/a%EF%BC%9A/subscriptions/x%EF%BC%9A",
    // Names that go on after a space, a bracket or a plus.
    "/me/drive/items/1/workbook/worksheets/Subscriptions%20Q4", "/me/drive/items/1/children/Subscriptions(1).xlsx/content", "/users/subscriptions+news@example.com/sendMail",
  ]) {
    for (const method of ["POST", "PUT", "PATCH", "DELETE"]) for (const send of both(f, { method, path })) await assert.rejects(send, blocked, method + path);
  }
  assert.equal(f.calls, 0);
  for (const path of ["/subscriptions", "/subscriptions/id", "/subscriptions('id')", "/%2573ubscriptions"]) for (const send of both(f, { method: "GET", path })) await send();
  for (const [path, method = "POST"] of [["/me/drive/items/1/children/subscriptions.txt/content", "PUT"], ["/me/drive/items/1/children/%73ubscriptions.txt/content", "PUT"],
    ["/me/drive/root:/subscriptions.txt:/content", "PUT"], ["/me/drive/root:/subscriptions/a%20b.txt:/content", "PUT"], ["/me/drive/root%3A/subscriptions/a.txt%3A/content", "PUT"],
    ["/me/drive/root:%2Fsubscriptions%2Fa.txt:/content", "PUT"], ["/drives/d/items/i:/subscriptions/100%25.txt:/content", "PUT"], ["/me/drive/root:/a%2520b.txt:/content", "PUT"],
    ["/sites/a.example:/sites/x:/drive/root:/subscriptions/a.txt:/content", "PUT"], ["/teams/t/channels/19:a@thread.tacv2/filesFolder:/subscriptions/a.txt:/content", "PUT"],
    ["/drives/d/root:/subscriptions/2026.xlsx:/content", "PUT"], ["/drives/D/items/I:/subscriptions:/children"], ["/me/drive/root:/subscriptions/2026.xlsx:", "PATCH"],
    // Other places where a file or site path can follow.
    ["/me/drive/special/approot:/subscriptions/a.txt:/content", "PUT"], ["/shares/u!a/root:/subscriptions/a.txt:/content", "PUT"], ["/shares/u!a/driveItem:/subscriptions/a.txt:/content", "PUT"], ["/sites/s/lists/l/items/3/driveItem:/subscriptions/a.txt:/content", "PUT"],
    ["/groups/g/drive/root:/subscriptions/a.txt:/content", "PUT"], ["/sites/a.example,1,2/drive/items/i:/subscriptions/a.txt:/content", "PUT"], ["/drives('d')/items('i'):/subscriptions/a.txt:/content", "PUT"],
    ["/sites/a.example:/sites/subscriptions:/lists/l/items"], ["/me/drive:/subscriptions/a.txt:/content", "PUT"], ["/drives/d:/subscriptions/a.txt:/content", "PUT"], ["/shares/u!a:/subscriptions/a.txt:/content", "PUT"],
    ["/me/drive/root:/Subscriptions%202026.xlsx:/content", "PUT"],
    ["/users/subscriptions@example.com/sendMail"], ["/subscriptions-report"], ["/me/drive/items/1/workbook/worksheets('Subscriptions')/range"], ["/me/drive/items/1/workbook/worksheets/Subscriptions_2026"],
  ]) for (const send of both(f, { method: method!, path: path! })) await send();
  assert.equal(f.calls, 66);
});

test("a subscription inside a body or a link target is refused, and other text is not read", async t => {
  const f = fixture(t);
  const path = "/me/drive/items/1/children";
  const target = "https://graph.microsoft.com/v1.0/subscriptions/id";
  const deep = { name: "a", folder: {}, children: [{ name: "b", Subscriptions: [{ notificationUrl: "https://other.test" }] }] };
  for (const body of [{ subscriptions: [] }, deep, [[deep]], { "subscriptions@odata.bind": ["x"] }, { " subscriptions ": null }, { SUBSCRIPTIONS: {} },
    { "owner@odata.bind": target }, { "items@odata.bind": ["users/x", "Subscriptions('id')"] }, { "@odata.id": target }, { "x@bind": "/%2573ubscriptions/id" }, JSON.stringify(deep)]) {
    for (const send of both(f, { method: "POST", path, body })) await assert.rejects(send, blocked, JSON.stringify(body));
  }
  for (const body of [{ "ｓubscriptions": [] }, { "sub\u00adscriptions": [] }, { a: [{ "sub\u200bscriptions": [] }] }, { "owner@odata\u200b.bind": target },
    { "subscrıptions": [] }, { "sub\ufe0fscriptions": [] }, { "owner@odata.bınd": target }, { "owner@odata.bind": "subscr%C4%B1ptions/id" }]) {
    for (const send of both(f, { method: "POST", path, body })) await assert.rejects(send, blocked, JSON.stringify(body));
  }
  // A content type that only resembles JSON, and a blank one.
  for (const type of ["application/json charset=utf-8", " "]) {
    for (const send of both(f, { method: "POST", path, body: " " + JSON.stringify(deep), headers: { "Content-Type": type } })) await assert.rejects(send, blocked);
  }
  assert.equal(f.calls, 0);
  const text = '"subscriptions": [] at https://graph.microsoft.com/v1.0/subscriptions/id';
  const mail = { message: { subject: "subscriptions", body: { contentType: "Text", content: text } } };
  for (const part of [{ path: "/me/sendMail", body: mail }, { path: "/me/messages/id/reply", body: { comment: text } },
    { path, body: { name: "subscriptions", folder: {}, subscriptionsCount: 1, parentReference: { path: "/drive/root:/subscriptions" } } },
    { path: "/groups", body: { "owners@odata.bind": ["https://graph.microsoft.com/v1.0/users/subscriptions@example.com"] } },
    // An upload is not JSON, whatever the file holds.
    { method: "PUT", path: "/me/drive/root:/a.json:/content", body: JSON.stringify(deep), headers: { "Content-Type": "text/plain" } }]) {
    for (const send of both(f, { method: "POST", ...part })) await send();
  }
  assert.equal(f.calls, 10);
});

test("a batch part cannot carry a text body that could be read as JSON, and a text upload still works", async t => {
  const f = fixture(t);
  const send = (body: unknown, type?: string) => graphRequest(f.grant, { path: "/v1.0/$batch", method: "POST", body: { requests: [
    { id: "a", method: "PUT", url: "/me/drive/root:/a.json:/content", body, ...type && { headers: { "Content-Type": type } } }] } });
  const text = JSON.stringify({ subscriptions: [] });
  for (const type of [undefined, " ", "application/json", "application/json charset=utf-8", "application/merge-patch+json"]) {
    await assert.rejects(send(btoa(text), type), invalid, type);
  }
  assert.equal(f.calls, 0);
  await send(text, "text/plain");
  await send(btoa(text), "application/octet-stream");
  await send({ name: "a" });
  assert.equal(f.calls, 3);
});

test("a batch step cannot be absolute, and a batch cannot hide in another one", async t => {
  const f = fixture(t);
  const step = { id: "a", method: "POST", url: "/subscriptions", body: {} };
  const post = (path: string, part: object) => graphRequest(f.grant, { path, method: "POST", body: { requests: [part] } });
  await assert.rejects(post("/v1.0/$batch", { ...step, url: origin + "/v1.0/subscriptions" }), invalid);
  for (const name of ["%2524batch", "%252524batch", "$batch.", "$batch;v=1", "$batch()", "%20$batch", "v1.0/$batch", "me:/$batch",
    "drives:/$batch", "me/drive/root:/$batch", "me/drive/root:/$batch:/content", "$ba%C2%ADtch", "%EF%BC%84batch", "$b%EF%B8%8Fatch"]) {
    await assert.rejects(post("/v1.0/" + name, step), invalid, name);
    await assert.rejects(post("/v1.0/$batch", { ...step, url: "/" + name, body: { requests: [step] } }), invalid, name);
  }
  assert.equal(f.calls, 0);
});

test("text that is slow to normalize as a whole does not hold up a request", async t => {
  const f = fixture(t);
  // Combining marks of alternating classes, a Kirat Rai vowel sign, and a Hangul vowel before Gurung Khema vowel signs.
  for (const [unit, count] of [["\u0316\u0301", 60_000], ["\u{16D68}", 60_000], ["\u1161" + "\u{16121}".repeat(30), 1_950]] as const) {
    // A link target is compared after each decoding.
    const body = { "owner@odata.bind": "%252541" + unit.repeat(count) };
    const start = performance.now();
    for (const send of both(f, { method: "POST", path: "/groups", body })) await send();
    assert.ok(performance.now() - start < 1_000, unit.slice(0, 2));
  }
  assert.equal(f.calls, 6);
});

test("long names pass in ASCII and in other scripts", async t => {
  const f = fixture(t);
  const item = "/sites/contoso.sharepoint.com,11111111-1111-1111-1111-111111111111,22222222-2222-2222-2222-222222222222/drives/b!" + "x".repeat(64);
  const parts = [{ method: "PUT", path: item + "/root:/" + encodeURIComponent("資料").repeat(200) + ":/content", body: "x", headers: { "Content-Type": "text/plain" } },
    { method: "PATCH", path: item + "/root:/" + encodeURIComponent("e\u0301\u0323").repeat(400), body: {} },
    { method: "POST", path: "/me/extensions", body: { ["x".repeat(100_000)]: 1, ["é".repeat(5_000)]: 1 } }];
  for (const part of parts) for (const send of both(f, part)) await send();
  assert.equal(f.calls, 6);
});
