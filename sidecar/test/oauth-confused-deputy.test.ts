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
test("clean, escaped, non-framable, one-use consent, fresh credentials and frozen redirect", async () => {
  const { begin, logs, db } = await setup();
  const { cb, page, approve } = await begin();
  expect(cb.status).toBe(303);
  expect(cb.headers.location).toMatch(/^\/consent\/[A-Za-z0-9_-]+$/);
  expect(page.headers["content-security-policy"]).toContain("frame-ancestors 'none'");
  expect(page.headers["cache-control"]).toBe("no-store");
  expect(page.body).toContain("&lt;test@example.org&gt;");
  expect(page.body).toContain(params.client_id);
  expect(page.body).toMatch(/value="Read-Only" checked/);
  expect(page.body).not.toMatch(/initial-refresh|pre-consent/);
  expect(JSON.stringify([...db.rows.values()])).not.toMatch(/initial-refresh|pre-consent/);
  expect((await approve("Full Access", "bad")).status).toBe(400);
  const success = await approve();
  expect(success.headers.location).toContain(params.redirect_uri + "?");
  expect(success.headers.location).toContain("state=clientState");
  expect((await approve()).status).toBe(400);
  expect(logs.join()).not.toMatch(/canary|@|initial-refresh|pre-consent/);
});
test("incremental consent is bound to original identity and cookie", async () => {
  const { begin, call, exchange, refresh } = await setup();
  const { cookie, approve } = await begin();
  refresh.mockRejectedValueOnce(new Interaction("claims-challenge"));
  const next = new URL((await approve()).headers.location!);
  expect(next.searchParams.get("claims")).toBe("claims-challenge");
  expect(next.searchParams.get("scope")).toBe("read openid offline_access");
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
  const page = await call(cb.headers.location!, undefined, { cookie });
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
