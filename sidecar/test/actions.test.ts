import http from "node:http";
import { expect, test, vi } from "vitest";
import { createLocalJWKSet, exportJWK, generateKeyPair, SignJWT } from "jose";
import type { Config } from "../src/config.ts";
import { initialize } from "../src/http/server.ts";
import { now, Denied, Unavailable } from "../src/store/types.ts";
import { Entra } from "../src/entra/oauth-client.ts";
import { installActions } from "../src/http/action-routes.ts";
import { revision } from "../src/catalog.ts";
import { compactFixture, protocol } from "./compact-fixture.ts";
import { client, identity, listen } from "./web.ts";

const send = {
  kind: "direct",
  operation: "send-mail",
  revision,
  arguments: { to: "recipient@example.invalid", subject: "<test>", text: "Hello\n<script>evil()</script>" },
  requestId: "a_customer_request",
};

const origin = "https://mcp.example.com";
const next = { ...send, requestId: "a_second_request" };
const csrf = (body: string) => /name="csrf" value="([^"]+)"/.exec(body)?.[1] ?? "";
const cookie = (headers: http.IncomingHttpHeaders) => headers["set-cookie"]?.[0]?.split(";")[0] ?? "";

async function fixture(modern=false) {
  // Simulate human pauses between pages without sleeping through the
  // source and storage quotas. Race participants still share one store.
  const clock = vi.spyOn(Date, "now").mockReturnValue(Date.now());
  const advance = (seconds = 1) => clock.mockReturnValue(Date.now() + seconds * 1000);
  const state = { lost: false, throttle: false, accepted: async () => {} };
  const calls: { token?: string; name: string; arguments: unknown }[] = [];
  const listener = await listen(http.createServer(async (req, res) => {
    let body = "";
    for await (const chunk of req) body += chunk;
    const { id, params } = JSON.parse(body);
    calls.push({ token: req.headers.authorization, ...params });
    await state.accepted();
    if (state.lost) return res.destroy();
    if (state.throttle) {
      res.writeHead(429);
      res.end();
      return;
    }
    const mail = params.name === "send-mail";
    res.writeHead(200, { "content-type": "application/json" });
    res.end(JSON.stringify({
      jsonrpc: "2.0", id, result: {
        content: [{ type: "text", text: JSON.stringify(mail ? { message: "OK!" } : { id: "created" }) }],
        _meta: { http_status: mail ? 202 : 201 },
      },
    }));
  }));
  const app = await compactFixture({
    PRESETS: JSON.stringify([{ name: "Read-Only", origin: "http://127.0.0.1:1" }, { name: "Full Access", origin: listener }]),
  });
  installActions(app.rt);
  const pair = await app.connect({ send: "write", calendars: "write", tasks: "write" });
  const execute = async (args: object, token = pair.access_token) => {
    advance();
    const {headers,meta}=protocol(modern,"execute");
    const response = await app.rpc(token, "tools/call", { name: "execute", arguments: args, _meta:meta },headers);
    return JSON.parse(response.body).result?.structuredContent;
  };
  const exchangeAction = vi.spyOn(app.rt.entra, "exchangeAction").mockImplementation(async () => ({
    ...identity, label: "alice@example.org", access: "single-use", expires: now() + 3600,
  }));
  const restart = async () => {
    const rt = await initialize(app.c, app.db, () => true, app.rt.entra);
    installActions(rt);
    Object.assign(app.rt, rt);
  };
  const beginReview = async (url: string) => {
    advance();
    const start = await app.call(new URL(url).pathname);
    expect(start.status).toBe(200);
    expect(start.body).not.toContain(send.arguments.to);
    const headers = { origin, cookie: cookie(start.headers) };
    const signIn = await app.call("/actions/start", new URLSearchParams({ csrf: csrf(start.body) }), headers);
    expect(signIn.status).toBe(303);
    const params = new URL(signIn.headers.location!).searchParams;
    const callback = (value = headers.cookie) =>
      app.call("/callback?" + new URLSearchParams({
        code: "action-code", state: params.get("state")!, iss: identity.issuer,
      }), undefined, { cookie: value });
    return { params, callback };
  };
  const review = async (url: string) => {
    const { params, callback } = await beginReview(url);
    const page = await callback();
    expect(page.status).toBe(200);
    const headers = { origin, cookie: cookie(page.headers) };
    const post = (decision = "approve", extras = {}, overrides = {}) => {
      advance();
      return app.call("/actions/decision", new URLSearchParams({ csrf: csrf(page.body), decision, ...extras }),
        { ...headers, ...overrides });
    };
    return { params, page, post, callback, headers };
  };
  const poll = (ticket: string, token?: string) => execute({ kind: "status", ticket }, token);
  return { ...app, pair, calls, execute, poll, beginReview, review, exchangeAction, restart, state, advance };
}

test("compact writes produce an opaque review link and a distinct status-only ticket", async () => {
  const { execute, calls, c, db } = await fixture();
  const pending = await execute(send);
  expect(pending).toMatchObject({ status: "pending", ticket: expect.any(String), approvalUrl: expect.any(String) });
  expect(new URL(pending.approvalUrl).origin).toBe(c.PUBLIC_BASE_URL);
  expect(pending.approvalUrl).not.toContain(pending.ticket);
  expect(await execute({ kind: "status", ticket: pending.ticket })).toEqual({ status: "pending" });
  const stored = JSON.stringify([...db.rows.values(), pending]);
  for (const marker of ["recipient@example", "evil()", send.requestId, identity.refresh])
    expect(stored).not.toContain(marker);
  expect(calls).toHaveLength(0);
});

test.each([false,true])("cold approval sends exactly the reviewed plain text, modern=%s", async modern => {
  const { execute, calls, db, logs, call, poll, review, restart, exchangeAction, pair } = await fixture(modern);
  const pending = await execute(send);
  const before = db.calls;
  const preview = await call(new URL(pending.approvalUrl).pathname);
  expect(preview.body).not.toMatch(/recipient|Hello|example\.org|evil/);
  expect(preview.headers["cache-control"]).toBe("no-store");
  expect(db.calls).toBe(before);
  expect(exchangeAction).not.toHaveBeenCalled();
  await restart();
  const { params, page, post, callback } = await review(pending.approvalUrl);
  expect(params.get("scope")).toBe("Mail.Send openid profile");
  expect(params.get("prompt")).toBe("login");
  expect(params.get("max_age")).toBe("0");
  expect(params.get("redirect_uri")).toBe(origin + "/callback");
  expect(params.get("code_challenge_method")).toBe("S256");
  expect(page.headers["content-security-policy"]).toContain("frame-ancestors 'none'");
  expect(page.headers["referrer-policy"]).toBe("strict-origin");
  for (const value of [identity.tid, identity.oid, "alice@example.org", client, send.arguments.to,
    "&lt;test&gt;", "Hello\n&lt;script&gt;evil()&lt;/script&gt;", "outside your organization"])
    expect(page.body).toContain(value);
  expect(page.body).not.toMatch(/<script|single-use|initial-refresh/);
  expect(JSON.stringify([...db.rows.values()])).not.toMatch(/single-use|initial-refresh|delegated/);
  expect((await callback()).status).toBe(403);
  expect(exchangeAction).toHaveBeenCalledOnce();
  expect(calls).toHaveLength(0);
  await restart();
  expect((await post()).body).toContain("Request accepted");
  expect((await post()).body).toContain("Request accepted");
  expect(await poll(pending.ticket)).toEqual({ status: "completed" });
  expect(await execute(send)).toEqual({ status: "completed", ticket: pending.ticket });
  expect(calls).toEqual([{
    token: "Bearer single-use", name: "send-mail",
    arguments: { confirm: true, body: { Message: {
      subject: send.arguments.subject, body: { contentType: "text", content: send.arguments.text },
      toRecipients: [{ emailAddress: { address: send.arguments.to } }],
    } } },
  }]);
  const traces = logs.join("");
  for (const value of [send.arguments.to, send.requestId, pending.ticket, "single-use", pair.access_token,
    "action-code", csrf(page.body), params.get("state")!, new URL(pending.approvalUrl).pathname])
    expect(traces).not.toContain(value);
  const payload = [...db.rows.values()].find(d => d.type === "action" && d.id !== "index");
  expect(payload?.box).toBeUndefined();
});

test.each([
  ["create-calendar", "name", "Calendars.ReadWrite"],
  ["create-todo-task-list", "displayName", "Tasks.ReadWrite"],
])("one fresh scope and one frozen argument for %s", async (operation, name, scope) => {
  const { execute, review, calls } = await fixture();
  const args = { [name]: "Schedule" };
  const ticket = await execute({ ...send, operation, arguments: args });
  const { page, params, post } = await review(ticket.approvalUrl);
  expect(page.body).toContain("Schedule");
  expect(params.get("scope")).toBe(scope + " openid profile");
  expect((await post()).body).toContain("Request accepted");
  expect(calls).toEqual([{ name: operation, token: "Bearer single-use", arguments: { body: args, confirm: true } }]);
});

test("decline and expiry survive a restart with zero listener calls and no retained declined payload", async () => {
  const { db, execute, review, restart, poll, calls, call, advance } = await fixture();
  const first = await execute(send);
  const a = await review(first.approvalUrl);
  expect((await a.post("decline")).body).toContain("Request declined");
  expect([...db.rows.values()].some(d => d.type === "action" && d.id !== "index" && !!d.box)).toBe(false);
  const b = await execute(next);
  const untouched = await execute({ ...next, requestId: "an_ignored_request" });
  const page = await review(b.approvalUrl);
  await restart();
  advance(300);
  expect((await call(new URL(untouched.approvalUrl).pathname)).body).toContain("Review link expired");
  expect((await page.post("approve", {}, { cookie: "" })).body).toContain("Review link expired");
  expect(await poll(untouched.ticket)).toEqual({ status: "expired" });
  expect(await poll(b.ticket)).toEqual({ status: "expired" });
  expect(await poll(first.ticket)).toEqual({ status: "declined" });
  expect(calls).toHaveLength(0);
});

test.each([{ tid: identity.oid }, { oid: identity.tid }])("a different Microsoft account cannot see or approve the effect %#", async mismatch => {
  const { exchangeAction, execute, beginReview, calls, poll } = await fixture();
  const ticket = await execute(send);
  const { callback } = await beginReview(ticket.approvalUrl);
  expect((await callback("")).status).toBe(403);
  expect(exchangeAction).not.toHaveBeenCalled();
  exchangeAction.mockResolvedValueOnce({ ...identity, ...mismatch });
  const response = await callback();
  expect(response.status).toBe(403);
  expect(response.body).not.toContain(send.arguments.to);
  expect((await callback()).status).toBe(403);
  expect(exchangeAction).toHaveBeenCalledOnce();
  expect(await poll(ticket.ticket)).toEqual({ status: "pending" });
  expect(calls).toHaveLength(0);
});

test("strict origin, cookie, CSRF, fields, authenticated grant and immutable payload", async () => {
  const { execute, poll, review, calls, call, connect, db } = await fixture();
  expect(await execute({ ...send, confirm: true })).toBeUndefined();
  const pending = await execute(send);
  const other = await connect({ send: "write" });
  expect(await poll(pending.ticket, other.access_token)).toBeUndefined();
  expect(await poll(pending.approvalUrl)).toBeUndefined();
  const { post, headers, page } = await review(pending.approvalUrl);
  for (const overrides of [{ origin: "" }, { origin: "https://wrong.invalid" }, { cookie: "" },
    { cookie: headers.cookie + "; " + headers.cookie }])
    expect((await post("approve", {}, overrides)).status).toBe(403);
  for (const extra of [{ csrf: "invalid" }, { to: "attacker@example.org" }, { confirm: "true" }])
    expect((await post("approve", extra)).status).toBe(403);
  const dup = new URLSearchParams({ decision: "approve", csrf: csrf(page.body) });
  dup.append("decision", "approve");
  expect((await call("/actions/decision", dup, headers)).status).toBe(400);
  const stored = [...db.rows.values()].find(d => d.type === "action" && d.id !== "index")!;
  stored.box!.ciphertext = "corrupt";
  expect((await post()).status).toBeGreaterThanOrEqual(400);
  expect(calls).toHaveLength(0);
});

test("one racing idempotency key can never approve two different recipients, including after key rotation", async () => {
  const { execute, c, restart, review, calls } = await fixture();
  const altered = { ...send, arguments: { ...send.arguments, to: "other@example.org" } };
  const results = await Promise.all([execute(send), execute(altered)]);
  expect(results.filter(Boolean)).toHaveLength(1);
  c.MASTER_KEYS.set("next", Buffer.alloc(32, 9));
  c.ACTIVE_KID = "next";
  await restart();
  const [accepted, refused] = results[0] ? [send, altered] : [altered, send];
  expect(await execute(refused)).toBeUndefined();
  const repeated = await execute(accepted);
  expect(repeated.ticket).toBe(results.find(Boolean).ticket);
  const { page, post } = await review(repeated.approvalUrl);
  expect(page.body).toContain(accepted.arguments.to);
  expect((await post()).body).toContain("Request accepted");
  expect(calls).toHaveLength(1);
});

test("competing approved tickets and a crash after listener acceptance leave one unreleasable claim", async () => {
  const { execute, review, calls, db, state, restart, poll, pair, rt, advance, refresh } = await fixture();
  const a = await execute(send);
  const b = await execute(next);
  const first = await review(a.approvalUrl);
  const second = await review(b.approvalUrl);
  state.accepted = async () => {
    // Simulate losing the process before the result could be written.
    vi.spyOn(db, "batch").mockRejectedValueOnce(new Unavailable());
  };
  const results = await Promise.all([first.post(), second.post()]);
  expect(results.some(response => response.body.includes("Matching request blocked"))).toBe(true);
  expect(calls).toHaveLength(1);
  await restart();
  const states = [await poll(a.ticket), await poll(b.ticket)];
  expect(states).toContainEqual({ status: "unknown" });
  expect(states).toContainEqual({
    status: "unknown", matchingRequest: true,
    message: "A matching request may already have run. Do not repeat it.",
  });
  const duplicate = states[0].matchingRequest ? first : second;
  expect((await duplicate.post()).body).toContain("A matching request may already have run. Do not repeat it.");
  await first.post();
  await second.post();
  // Even a long-lived, repeatedly renewed grant may not forget an abandoned claim.
  refresh.mockImplementation(async () => ({ access: "next", refresh: "next", expires: now() + 3600 }));
  advance(50 * 86400);
  const rotated = await rt.grants.rotate(pair.refresh_token, client);
  advance(50 * 86400);
  const latest = await rt.grants.rotate(rotated.refresh_token, client);
  const repeat = await execute({ ...send, requestId: "after_a_long_time" }, latest.access_token);
  expect(repeat.status).toBe("unknown");
  expect(repeat.approvalUrl).toBeUndefined();
  expect(calls).toHaveLength(1);
});

test("an ambiguous response requires separate verification, a new key and a fresh decision", async () => {
  const { execute, review, calls, state, restart, poll, pair, rt, advance, refresh } = await fixture();
  state.lost = true;
  const a = await execute(send);
  const first = await review(a.approvalUrl);
  expect((await first.post()).body).toContain("Outcome unknown");
  await restart();
  expect(await poll(a.ticket)).toEqual({ status: "unknown" });
  expect((await first.post()).body).toContain("Outcome unknown");
  const during = await execute({ ...next, arguments: { ...next.arguments, to: next.arguments.to.toUpperCase() } });
  expect(during.status).toBe("unknown");
  expect(during.approvalUrl).toBeUndefined();
  expect(calls).toHaveLength(1);
  advance(86400 + 301);
  refresh.mockResolvedValue({ access: "next", refresh: "next", expires: now() + 3600 });
  const fresh = await rt.grants.rotate(pair.refresh_token, client);
  const create = (requestId: string) => execute({ ...send, requestId }, fresh.access_token);
  const hold = await review((await create("keep_the_blocked_send")).approvalUrl);
  expect(hold.params.get("scope")).toBe("openid profile");
  expect(hold.params.get("max_age")).toBe("0");
  expect(hold.page.body).toContain("Review a matching request");
  expect((await hold.post("decline")).body).toContain("Block kept");
  expect(await poll(a.ticket, fresh.access_token)).toEqual({ status: "unknown" });
  const check = await create("verify_uncertain_send");
  expect(check).toMatchObject({ status: "unknown", reconciliationRequired: true });
  const page = await review(check.approvalUrl);
  expect(page.params.get("scope")).toBe("openid profile");
  expect(page.page.body).toContain("risk of a duplicate");
  expect((await page.post()).status).toBe(403);
  expect((await page.post("reconcile")).status).toBe(403);
  expect((await page.post("reconcile", { checked: "yes" })).body).toContain("Block cleared");
  expect(calls).toHaveLength(1);
  expect(await create(send.requestId)).toEqual({ status: "unknown", ticket: a.ticket });
  expect((await create("verify_uncertain_send")).approvalUrl).toBeUndefined();
  const newRequest = await create("separately_confirmed");
  state.lost = false;
  const final = await review(newRequest.approvalUrl);
  expect(calls).toHaveLength(1);
  expect((await final.post()).body).toContain("Request accepted");
  expect(calls).toHaveLength(2);
});

test("a listener 429 never retries and old tickets cannot resubmit", async () => {
  const { execute, calls, state, poll, review } = await fixture();
  state.throttle = true;
  const a = await execute(send);
  const first = await review(a.approvalUrl);
  expect((await first.post()).body).toContain("Request blocked");
  expect(await poll(a.ticket)).toEqual({ status: "failed" });
  expect(await execute(next)).toMatchObject({ status: "unknown", matchingRequest: true });
  await first.post();
  expect(calls).toHaveLength(1);
});

test("revocation purges all pending content in the separate partition before the decision", async () => {
  const { execute, calls, pair, db, rt, review } = await fixture();
  const first = await execute(send);
  await execute(next);
  const { post } = await review(first.approvalUrl);
  const grant = await rt.grants.session(pair.access_token);
  expect(await db.children(grant.pk)).toHaveLength(3);
  await rt.grants.revoke(pair.refresh_token);
  expect([...db.rows.values()].some(d => d.type === "action" && d.box)).toBe(false);
  expect((await post()).status).toBe(403);
  expect(calls).toHaveLength(0);
});

test("a revocation immediately after the claim cannot dispatch, even with a warm session", async () => {
  const { execute, calls, pair, db, rt, review } = await fixture();
  const ticket = await execute(send);
  const { post } = await review(ticket.approvalUrl);
  const batch = db.batch.bind(db);
  const hook = vi.spyOn(db, "batch").mockImplementation(async (pk, changes) => {
    const ok = await batch(pk, changes);
    if (pk.startsWith("actions:") && changes.some(c => c.kind === "replace" && c.doc.status === "consumed")) {
      hook.mockRestore();
      await rt.grants.revoke(pair.refresh_token);
    }
    return ok;
  });
  expect((await post()).body).toContain("Outcome unknown");
  expect(calls).toHaveLength(0);
});

async function signedExchange(c: Config) {
  const keys = await generateKeyPair("RS256");
  const jwks = createLocalJWKSet({ keys: [await exportJWK(keys.publicKey)] });
  const entra = new Entra(c, jwks, () => true, true, async () => ({ client_secret: "synthetic" }));
  const sign = (nonce: string, aud = c.ENTRA_CLIENT_ID) => new SignJWT({
    tid: identity.tid, oid: identity.oid, iss: identity.issuer, aud, nonce, acct: 0, auth_time: now(), exp: now() + 120,
  }).setProtectedHeader({ alg: "RS256" }).sign(keys.privateKey);
  return { entra, sign };
}

test("action sign-in requires its Graph scope and signed identity even with prior consent", async () => {
  const { c } = await fixture();
  const { entra, sign } = await signedExchange(c);
  const started = now();
  const { nonce, verifier } = entra.authorizeAction("Mail.Send");
  let id_token = await sign(nonce);
  let scope: unknown;
  let refresh_token: string | undefined;
  const exchange = (challenge = nonce) =>
    entra.exchangeAction("code", verifier, challenge, identity.issuer, "Mail.Send", started);
  vi.spyOn(globalThis, "fetch").mockImplementation(async (_input, init) => {
    const params = new URLSearchParams(String(init!.body));
    expect(params.get("scope")).toBe("Mail.Send openid profile");
    expect(params.get("code_verifier")).toBe(verifier);
    return Response.json({ scope, id_token, access_token: "action-token", refresh_token, expires_in: 600 });
  });
  for (scope of [
    undefined, null, ["Mail.Send"], "", "Mail.Send.Shared", "openid profile email User.Read Calendars.ReadWrite",
    "Mail.Send https://graph.microsoft.com/offline_access", "Mail.Send .default", "Mail.Send User.Export.All",
    "Mail.Send\tUser.Read", "Mail.Send\n", "  ", "\tMail.Send", "Mail.Send https://other.invalid/Mail.Send",
    "Mail.Send https://GRAPH.microsoft.com/User.Read", "Mail.Send TasKs.ReadWrite",
    "Mail.Send api://other/User.Read", "Mail.Send https://graph.microsoft.com.evil.invalid/User.Read",
    "Mail.Send https://graph.microsoft.com//User.Read", "Mail.Send https://graph.microsoft.com/User.Read?x",
    "Mail.Send https://graph.microsoft.com/email", "Mail.Send https://graph.microsoft.com/Unknown.Read",
  ])
    await expect(exchange()).rejects.toThrow(Denied);
  scope = "openid profile email https://graph.microsoft.com/Mail.Send https://graph.microsoft.com/User.Read";
  await expect(exchange("wrong-nonce")).rejects.toThrow(Denied);
  id_token = await sign(nonce, "other-client");
  await expect(exchange()).rejects.toThrow(Denied);
  id_token = await sign(nonce);
  expect(await exchange()).toMatchObject({ access: "action-token" });
  refresh_token = "surprise";
  for (scope of [
    ["openid", "profile", "email", ...c.ALLOWED_SCOPES].join(" "),
    "  OPENID profile  email   offline_access  https://graph.microsoft.com/mail.SEND  USER.read   ",
    "mail.send",
  ])
    expect(await exchange()).toEqual({
      tid: identity.tid, oid: identity.oid, label: identity.oid, access: "action-token", expires: started + 600,
    });
  c.ALLOWED_SCOPES.push("Unreviewed.Read");
  c.ENTRA_SCOPES!.push("Unreviewed.Read");
  scope = "Mail.Send Unreviewed.Read";
  await expect(exchange()).rejects.toThrow(Denied);
  c.ENTRA_SCOPES = undefined; // Production discovers listener scopes.
  scope = "Mail.Send User.Read";
  expect(await exchange()).toMatchObject({ access: "action-token" });
  c.ALLOWED_SCOPES = c.ALLOWED_SCOPES.filter(s => s !== "User.Read");
  await expect(exchange()).rejects.toThrow(Denied);
  const auth = entra.authorizeAction(null);
  expect(auth.url.searchParams.get("scope")).toBe("openid profile");
  expect(auth.url.searchParams.get("prompt")).toBe("login");
  vi.spyOn(globalThis, "fetch").mockImplementation(async (_input, init) => {
    expect(new URLSearchParams(String(init!.body)).get("scope")).toBe("openid profile");
    return Response.json({ id_token, scope: "openid profile", access_token: "discard", refresh_token });
  });
  const result = await entra.exchangeAction("code", verifier, nonce, identity.issuer, null, started);
  expect(result).toEqual({ tid: identity.tid, oid: identity.oid, label: identity.oid });
});

test("prior Graph consent cannot expand a send-only grant or authorize a second effect", async () => {
  const { c, rt, connect, execute, calls, exchangeAction, beginReview, call } = await fixture();
  const { entra, sign } = await signedExchange(c);
  exchangeAction.mockImplementationOnce(entra.exchangeAction.bind(entra));
  const { access_token } = await connect({ send: "write" });
  const pending = await execute(send, access_token);
  const { params, callback } = await beginReview(pending.approvalUrl);
  expect(params.getAll("scope")).toEqual(["Mail.Send openid profile"]);
  const id_token = await sign(params.get("nonce")!);
  const tokenExchange = vi.spyOn(globalThis, "fetch").mockImplementationOnce(async (_input, init) => {
    expect(new URLSearchParams(String(init!.body)).getAll("scope")).toEqual(["Mail.Send openid profile"]);
    return Response.json({
      id_token, scope: "openid profile email Mail.Send User.Read Calendars.ReadWrite Tasks.ReadWrite",
      access_token: "broad-action", refresh_token: "unexpected", expires_in: 600,
    });
  });
  const page = await callback();
  tokenExchange.mockRestore();
  expect(page.status).toBe(200);
  expect(page.body).not.toMatch(/broad-action|unexpected|Calendars.ReadWrite/);
  expect(calls).toHaveLength(0);
  const result = await call("/actions/decision", new URLSearchParams({ csrf: csrf(page.body), decision: "approve" }),
    { origin, cookie: cookie(page.headers) });
  expect(result.body).toContain("Request accepted");
  expect((await rt.grants.session(access_token)).scopes).toEqual(["Mail.Send"]);
  expect(await execute({
    ...next, operation: "create-calendar", arguments: { name: "Unapproved" },
  }, access_token)).toBeUndefined();
  expect(calls).toMatchObject([{ name: "send-mail", token: "Bearer broad-action" }]);
});

test("the pending cap never expands a grant family or extends the first ticket's deadline", async () => {
  const { execute, pair, rt, db, advance } = await fixture();
  const first = await execute(send);
  for (let i = 1; i < 16; i++) expect((await execute({ ...send, requestId: send.requestId + i })).status).toBe("pending");
  expect(await execute(next)).toBeUndefined();
  expect((await execute(send)).expiresAt).toEqual(first.expiresAt);
  const grant = await rt.grants.session(pair.access_token);
  expect(await db.children(grant.pk)).toHaveLength(3);
  const rows = [...db.rows.values()].filter(d => d.type === "action" && d.id !== "index");
  expect(rows).toHaveLength(16);
  expect(rows.every(d => d.ttl <= 300)).toBe(true);
  advance(301);
  expect((await execute(next)).status).toBe("pending");
  expect((await execute(send)).status).toBe("expired");
});

test.each([identity.oid, "guest_external.example#EXT#@example.onmicrosoft.com"])(
  "the sign-in name is never presented as a verified outgoing address %#",
  async label => {
    const { exchangeAction, review, execute, calls } = await fixture();
    exchangeAction.mockResolvedValueOnce({ ...identity, label, expires: now() + 600 });
    const { page, params, post } = await review((await execute(send)).approvalUrl);
    expect(params.get("scope")).toBe("Mail.Send openid profile");
    expect(page.body).toContain("Sending account");
    expect(page.body).toContain(label === identity.oid ? "Sign-in name unavailable" : "Sign-in name · <bdi>" + label);
    expect(page.body.split(identity.oid)).toHaveLength(2);
    expect(page.body).toContain(identity.tid);
    expect(page.body).toContain("Microsoft sends from this account’s mailbox.");
    expect(page.body).toContain("outgoing email address is unverified and may differ from the sign-in name");
    expect(page.body).toContain("Cancel if you’re unsure.");
    await post("decline");
    expect(calls).toHaveLength(0);
  },
);

test("the callback checks signed freshness against the sealed login challenge, independent of ticket creation", async () => {
  const { execute, c, rt, advance, calls, beginReview } = await fixture();
  const keys = await generateKeyPair("RS256");
  const jwks = createLocalJWKSet({ keys: [await exportJWK(keys.publicKey)] });
  rt.entra = new Entra(c, jwks, () => true, true, async () => ({ client_secret: "synthetic" }));
  const { approvalUrl } = await execute(send);
  let id_token: string;
  vi.spyOn(globalThis, "fetch").mockImplementation(async () =>
    Response.json({ id_token, scope: "Mail.Send", access_token: "synthetic", expires_in: 600 }));
  for (const skew of [-1, 0]) {
    advance(30);
    const { params, callback } = await beginReview(approvalUrl);
    id_token = await new SignJWT({
      tid: identity.tid, oid: identity.oid, iss: identity.issuer, aud: c.ENTRA_CLIENT_ID,
      nonce: params.get("nonce"), acct: 0, auth_time: now() + skew, exp: now() + 120,
    }).setProtectedHeader({ alg: "RS256" }).sign(keys.privateKey);
    advance(10);
    const result = await callback();
    expect(result.status).toBe(skew < 0 ? 403 : 200);
    expect(result.body.includes(send.arguments.to)).toBe(skew === 0);
  }
  expect(calls).toHaveLength(0);
});

test("concurrent independent listener successes both survive an index ETag conflict", async () => {
  const { execute, review, db, state, calls, poll, restart } = await fixture();
  const first = await execute(send);
  const second = await execute({ ...next, arguments: { ...next.arguments, to: "other@example.org" } });
  const a = await review(first.approvalUrl);
  const b = await review(second.approvalUrl);
  const entered = Promise.withResolvers<void>();
  const release = Promise.withResolvers<void>();
  const ready = Promise.withResolvers<void>();
  state.accepted = async () => {
    if (calls.length === 1) entered.resolve();
    else release.resolve();
    await release.promise;
  };
  // Both dispatches are already claimed. Force their outcome batches to
  // compare the same ETag regardless of which HTTP response arrives first.
  const batch = db.batch.bind(db);
  let completions = 0;
  vi.spyOn(db, "batch").mockImplementation(async (pk, changes) => {
    if (pk.startsWith("actions:") && changes.length === 1 && changes[0]!.id === "index") {
      if (++completions === 1) await ready.promise;
      else ready.resolve();
    }
    return batch(pk, changes);
  });
  const left = a.post();
  await entered.promise;
  const results = await Promise.all([left, b.post()]);
  expect(results.every(r => r.body.includes("Request accepted"))).toBe(true);
  await restart();
  expect(await poll(first.ticket)).toEqual({ status: "completed" });
  expect(await poll(second.ticket)).toEqual({ status: "completed" });
  expect(calls).toHaveLength(2);
});

test.each([true, false])("racing conditional claims for independent and identical requests (identical=%s)", async same => {
  const { execute, review, db, calls, poll } = await fixture();
  const a = await execute(send);
  const b = same ? await execute(send) : await execute({ ...next, arguments: { ...send.arguments, subject: "Other" } });
  const first = await review(a.approvalUrl);
  const second = same ? first : await review(b.approvalUrl);
  const gate = Promise.withResolvers<void>();
  const batch = db.batch.bind(db);
  let claims = 0;
  vi.spyOn(db, "batch").mockImplementation(async (pk, changes) => {
    if (pk.startsWith("actions:") && changes.some(c => c.kind === "replace" && c.doc.status === "consumed")) {
      if (++claims === 1) await gate.promise;
      else gate.resolve();
    }
    return batch(pk, changes);
  });
  await Promise.all([first.post(), second.post()]);
  expect(calls).toHaveLength(same ? 1 : 2);
  expect(await poll(a.ticket)).toEqual({ status: "completed" });
  expect(await poll(b.ticket)).toEqual({ status: "completed" });
});

test("an approval cannot adopt a new browser proof after a conditional conflict", async () => {
  const { execute, review, db, calls, poll } = await fixture();
  const request = await execute(send);
  const old = await review(request.approvalUrl);
  const batch = db.batch.bind(db);
  vi.spyOn(db, "batch").mockImplementationOnce(async (pk, changes) => {
    await review(request.approvalUrl);
    return batch(pk, changes);
  });
  expect((await old.post()).status).toBe(403);
  expect(await poll(request.ticket)).toEqual({ status: "pending" });
  expect(calls).toHaveLength(0);
});

test("exhausted completion conflicts leave an unknown claim without repeating the listener call", async () => {
  const { execute, review, db, calls, poll, state } = await fixture();
  const request = await execute(send);
  const { post } = await review(request.approvalUrl);
  const batch = db.batch.bind(db);
  let attempts = 0;
  state.accepted = async () => {
    vi.spyOn(db, "batch").mockImplementation(async (pk, changes) => {
      if (pk.startsWith("actions:") && changes[0]?.id === "index") {
        attempts++;
        return false;
      }
      return batch(pk, changes);
    });
  };
  expect((await post()).body).toContain("Outcome unknown");
  expect(attempts).toBe(5);
  expect(await poll(request.ticket)).toEqual({ status: "unknown" });
  expect((await post()).body).toContain("Outcome unknown");
  expect(calls).toHaveLength(1);
});
