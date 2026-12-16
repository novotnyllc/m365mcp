import { expect, test } from "vitest";
import { Interaction } from "../src/entra/oauth-client.ts";
import { identity, params, setup } from "./web.ts";

test("host, challenge and URI restrictions fail before Entra redirect or storage", async () => {
  const { call, db, resolver } = await setup();
  expect((await call("/authorize", undefined, { Host: "bad.example.org" })).status).toBe(400);
  for (const change of [
    { redirect_uri: "search-ms:test" },
    { redirect_uri: "http://other.org/cb" },
    { code_challenge_method: "plain" },
  ]) {
    const fields = { ...params, ...change };
    resolver.mockResolvedValueOnce({ client_id: params.client_id, redirect_uris: [fields.redirect_uri] });
    expect((await call("/authorize?" + new URLSearchParams(fields))).status).toBe(400);
  }
  expect((await call("/register", "{}")).status).toBe(404);
  expect((await call("/callback?admin_consent=True&tenant=canary")).status).toBe(200);
  expect(db.calls).toBe(0);
});
test("concurrent transactions never clobber one another, cookie is mandatory before code exchange", async () => {
  const { authorize, call, exchange, db } = await setup();
  const a = await authorize(),
    b = await authorize();
  expect(a.cookie).not.toBe(b.cookie);
  expect(a.auth.headers["set-cookie"]![0]).toMatch(/^__Host-txn-.*Secure.*HttpOnly.*SameSite=Lax/);
  expect(new URL(a.auth.headers.location!).searchParams.get("scope")).toBe("openid profile email offline_access");
  for (const cookie of ["", b.cookie, a.cookie + "x"])
    expect((await call("/callback?state=" + a.state + "&code=canary", undefined, { cookie })).status).toBe(400);
  expect(exchange).not.toHaveBeenCalled();
  expect(db.calls).toBe(0);
});
test("bound Entra denial returns only the client's state and an access_denied error", async () => {
  const { call, authorize, exchange, db } = await setup();
  const { state, cookie } = await authorize();
  const path = "/callback?state=" + state + "&error=access_denied&error_description=private";
  expect((await call(path)).status).toBe(400);
  expect((await call(path + "&code=conflicting", undefined, { cookie })).status).toBe(400);
  const denied = await call(path, undefined, { cookie });
  const target = new URL(denied.headers.location!);
  expect(target.origin + target.pathname).toBe(params.redirect_uri);
  expect(Object.fromEntries(target.searchParams)).toEqual({
    error: "access_denied", state: params.state, iss: "https://mcp.example.com",
  });
  expect(denied.headers["set-cookie"]![0]).toContain("Max-Age=0");
  expect(exchange).not.toHaveBeenCalled();
  expect(db.calls).toBe(0);
  const meta = JSON.parse((await call("/.well-known/oauth-authorization-server")).body);
  expect(meta.revocation_endpoint_auth_methods_supported).toEqual(["none"]);
});
test("transaction cookies expire with state and excess parallel starts are trimmed", async () => {
  const { call } = await setup();
  const cookies = Array.from({ length: 9 }, (_, i) => "__Host-txn-" + String(i).padStart(22, "0") + "=fixture");
  const auth = await call("/authorize?" + new URLSearchParams(params), undefined, {
    cookie: ["unrelated=keep", ...cookies].join("; "),
  });
  const headers = auth.headers["set-cookie"]!;
  expect(headers).toHaveLength(3);
  expect(headers[0]).toContain(cookies[0]!.split("=")[0] + "=; Path=/; Max-Age=0");
  expect(headers[1]).toContain(cookies[1]!.split("=")[0] + "=; Path=/; Max-Age=0");
  expect(headers[2]).toContain("Max-Age=600;");
  expect(headers.join()).not.toContain("unrelated");
});
test("clean, escaped, non-framable, one-use consent, fresh credentials and frozen redirect", async () => {
  const { begin, logs, db } = await setup();
  const { cb, page, approve } = await begin();
  expect(cb.status).toBe(303);
  expect(cb.headers.location).toMatch(/^\/consent\/[A-Za-z0-9_-]+$/);
  expect(page.headers["content-security-policy"]).toContain("frame-ancestors 'none'");
  expect(page.headers["cache-control"]).toBe("no-store");
  expect(page.body).toContain("&lt;test@example.org&gt;");
  expect(page.body).toContain(params.client_id);
  expect(page.body).toContain('name="preset" value="Read-Only" required');
  expect(page.body).not.toMatch(/name="preset"[^>]* checked/);
  expect(page.body).not.toMatch(/initial-refresh|pre-consent/);
  expect(JSON.stringify([...db.rows.values()])).not.toMatch(/initial-refresh|pre-consent/);
  expect((await approve("Full Access", "bad")).status).toBe(400);
  const success = await approve();
  expect(success.headers.location).toContain(params.redirect_uri + "?");
  expect(success.headers.location).toContain("state=clientState");
  expect((await approve()).status).toBe(400);
  expect(logs.join()).not.toMatch(/canary|@|initial-refresh|pre-consent/);
});
test("the browser can send its origin without exposing the consent path", async () => {
  const { begin, call, c, db, refresh } = await setup();
  const { cb, page, cookie } = await begin();
  expect(cb.headers["referrer-policy"]).toBe("no-referrer");
  expect(page.headers["referrer-policy"]).toBe("strict-origin");
  const csrf = /name="csrf" value="([^"]+)"/.exec(page.body)![1]!;
  const submit = (origin: string, token = csrf) =>
    call(cb.headers.location!, new URLSearchParams({ csrf: token, decision: "approve", preset: "Read-Only" }), {
      cookie,
      origin,
      referer: c.PUBLIC_BASE_URL + "/",
    });
  const calls = db.calls;
  for (const origin of ["null", "https://other.example.org"]) {
    expect((await submit(origin)).status).toBe(400);
  }
  expect(db.calls).toBe(calls);
  expect((await submit(c.PUBLIC_BASE_URL, "wrong")).status).toBe(400);
  expect(refresh).not.toHaveBeenCalled();
  const approved = await submit(c.PUBLIC_BASE_URL);
  expect(approved.status).toBe(302);
  expect(approved.headers.location).toContain(params.redirect_uri + "?code=");
  expect(approved.headers["referrer-policy"]).toBe("no-referrer");
  expect(refresh).toHaveBeenCalledTimes(1);
});
test("incremental consent is bound to original identity and cookie", async () => {
  const { begin, call, exchange, refresh } = await setup();
  const { cookie, approve } = await begin();
  refresh.mockRejectedValueOnce(new Interaction("claims-challenge"));
  const next = new URL((await approve()).headers.location!);
  expect(next.searchParams.get("claims")).toBe("claims-challenge");
  expect(next.searchParams.get("scope")).toBe("read openid profile offline_access");
  exchange.mockResolvedValueOnce({ ...identity, oid: identity.tid });
  const denied = await call("/callback?code=again&state=" + next.searchParams.get("state"), undefined, { cookie });
  expect(denied.status).toBe(403);
  expect(denied.headers.location).toBeUndefined();
});

test("optional stateless registration needs valid redirects and displays an unverified badge", async () => {
  const { call, db } = await setup({ ALLOW_DCR: "true" });
  const reply = await call("/register", JSON.stringify({ redirect_uris: [params.redirect_uri] }));
  expect(reply.status).toBe(201);
  const { client_id } = JSON.parse(reply.body);
  const location = "/authorize?" + new URLSearchParams({ ...params, client_id });
  expect((await call(location.replace(client_id, client_id + "a"))).status).toBe(400);
  const auth = await call(location);
  expect(db.calls).toBe(0);
  const cookie = auth.headers["set-cookie"]![0]!.split(";")[0]!;
  const state = new URL(auth.headers.location!).searchParams.get("state");
  const cb = await call("/callback?code=code&state=" + state, undefined, { cookie });
  const page = await call(cb.headers.location!, undefined, {
    cookie: cb.headers["set-cookie"]![0]!.split(";")[0]!,
  });
  expect(page.body).toContain("Unverified registration");
});
test("PKCE binds code to verifier, client and redirect, rotating tokens bind client", async () => {
  const { begin, call } = await setup();
  const { approve } = await begin();
  const code = new URL((await approve()).headers.location!).searchParams.get("code")!;
  const { verifier } = await import("./web.ts");
  const fields = {
    grant_type: "authorization_code",
    code,
    client_id: params.client_id,
    redirect_uri: params.redirect_uri,
    code_verifier: verifier,
  };
  for (const change of [
    { client_id: "other" },
    { redirect_uri: "https://other.invalid/" },
    { code_verifier: "x".repeat(43) },
  ]) {
    expect((await call("/token", new URLSearchParams({ ...fields, ...change }))).status).toBe(400);
  }
  const pair = JSON.parse((await call("/token", new URLSearchParams(fields))).body);
  const rotate = (client_id: string) =>
    call(
      "/token",
      new URLSearchParams({ client_id, grant_type: "refresh_token", refresh_token: pair.refresh_token }),
    );
  expect((await rotate("other")).status).toBe(400);
  const next = JSON.parse((await rotate(params.client_id)).body);
  expect(next.refresh_token).toHaveLength(86);
  expect(next.refresh_token).not.toBe(pair.refresh_token);
});
test("incremental return cannot issue twice from one approved transaction", async () => {
  const { begin, call, refresh } = await setup();
  const { cookie, approve } = await begin();
  refresh.mockRejectedValueOnce(new Interaction());
  const state = new URL((await approve()).headers.location!).searchParams.get("state");
  const callback = (code: string) => call("/callback?code=" + code + "&state=" + state, undefined, { cookie });
  expect((await callback("one")).status).toBe(302);
  expect((await callback("two")).status).toBe(400);
});

test("a valid pre-login cookie cannot spend storage on either consent method", async () => {
  const { authorize, call, db } = await setup();
  const { cookie } = await authorize();
  const txn = cookie.slice("__Host-txn-".length, cookie.indexOf("="));
  for (const body of [undefined, new URLSearchParams({ csrf: "forged", decision: "approve" })]) {
    expect((await call("/consent/" + txn, body, { cookie })).status).toBe(400);
  }
  expect(db.calls).toBe(0);
});

test("removed client fails during pending approval and at code redemption", async () => {
  const { begin, c, refresh, call } = await setup();
  const pending = await begin();
  const issued = await (await begin()).approve();
  const code = new URL(issued.headers.location!).searchParams.get("code")!;
  c.ALLOWED_CIMD_CLIENTS.push("https://other.example.org/");
  refresh.mockClear();
  expect((await pending.approve()).status).toBe(400);
  expect(refresh).not.toHaveBeenCalled();
  const { verifier } = await import("./web.ts");
  const answer = await call(
    "/token",
    new URLSearchParams({
      grant_type: "authorization_code",
      code,
      client_id: params.client_id,
      redirect_uri: params.redirect_uri,
      code_verifier: verifier,
    }),
  );
  expect(answer.status).toBe(400);
  expect(JSON.parse(answer.body).error).toBe("invalid_grant");
});

test.each(["warm", "client", "preset", "scope", "grace"])(
  "invalidate obsolete %s grant before any refresh",
  async (mode) => {
    const { login, c, rt, db, refresh } = await setup();
    const { initialize } = await import("../src/http/server.ts");
    const pair = await login();
    if (mode === "warm") await rt.grants.session(pair.access_token);
    if (mode === "grace") await rt.grants.rotate(pair.refresh_token, params.client_id);
    refresh.mockClear();
    if (mode === "client" || mode === "warm") c.ALLOWED_CIMD_CLIENTS.push("https://other.example.org/");
    if (mode === "preset") c.PRESETS.shift();
    if (mode === "scope" || mode === "grace") c.ENTRA_SCOPES = ["write"];
    const current = mode === "warm" ? rt : await initialize(c, db, () => true, rt.entra);
    if (mode === "warm") await expect(current.grants.session(pair.access_token)).rejects.toThrow();
    else await expect(current.grants.rotate(pair.refresh_token, params.client_id)).rejects.toThrow();
    expect(refresh).not.toHaveBeenCalled();
    expect([...db.rows.values()].filter((row) => row.pk.startsWith("grant:")).map((row) => row.status)).toEqual([
      "revoked",
    ]);
  },
);

test("a removed client cannot complete an outstanding Entra round trip", async () => {
  const { authorize, call, c, exchange, db } = await setup();
  const { cookie, state } = await authorize();
  c.ALLOWED_CIMD_CLIENTS.push("https://other.example.org/");
  expect((await call("/callback?code=code&state=" + state, undefined, { cookie })).status).toBe(403);
  expect(exchange).not.toHaveBeenCalled();
  expect(db.calls).toBe(0);
});
test("expired consent proof is rejected before reading the transaction", async () => {
  const { vi } = await import("vitest");
  const { begin, db, call } = await setup();
  const { cookie, cb } = await begin();
  const initial = db.calls;
  vi.spyOn(Date, "now").mockReturnValue(Date.now() + 600000);
  expect((await call(cb.headers.location!, undefined, { cookie })).status).toBe(400);
  expect(db.calls).toBe(initial);
});
