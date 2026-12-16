import dns from "node:dns/promises";
import { expect, test, vi } from "vitest";
import { decode } from "../src/crypto/tokens.ts";
import { Interaction } from "../src/entra/oauth-client.ts";
import { client, params, setup, verifier } from "./web.ts";

function authorize(redirect_uri: string, client_id = client) {
  return "/authorize?" + new URLSearchParams({ ...params, client_id, redirect_uri });
}

test.each(["127.0.0.1", "[::1]"])("CIMD binds the complete %s redirect through consent and PKCE", async (host) => {
  const { c, call, db, resolver, refresh } = await setup({ ALLOWED_CIMD_CLIENTS: client });
  const suffix = "/oauth/callback?name=a%20b&value=~%2f";
  const registered = "http://" + host + suffix;
  const runtime = "http://" + host + ":49152" + suffix;
  resolver.mockResolvedValueOnce({ client_id: client, redirect_uris: [registered] });
  const auth = await call(authorize(runtime));
  expect(auth.status).toBe(302);
  const signIn = new URL(auth.headers.location!);
  expect(signIn.origin).toBe("https://login.microsoftonline.com");
  const state = signIn.searchParams.get("state")!;
  expect(decode(c, "state", state)).toMatchObject({ binding: { redirect_uri: runtime } });
  expect(db.calls).toBe(0);
  const cb = await call("/callback?code=initial&state=" + state, undefined, {
    cookie: auth.headers["set-cookie"]![0]!.split(";")[0]!,
  });
  expect(cb.status).toBe(303);
  expect(cb.headers.location).toMatch(/^\/consent\/[\w-]+$/);
  const cookie = cb.headers["set-cookie"]![0]!.split(";")[0]!;
  const page = await call(cb.headers.location!, undefined, { cookie });
  expect(page.status).toBe(200);
  expect(page.headers.location).toBeUndefined();
  expect(page.body).toContain(runtime.replace("&", "&amp;"));
  expect(page.body).toContain("Approve only connections you started yourself");
  expect(page.body).toContain("public client ID");
  expect(refresh).not.toHaveBeenCalled();
  expect([...db.rows.values()].some((doc) => doc.type === "code")).toBe(false);
  if (host === "[::1]") refresh.mockRejectedValueOnce(new Interaction());
  const csrf = /name="csrf" value="([^"]+)"/.exec(page.body)![1]!;
  let result = await call(
    cb.headers.location!,
    new URLSearchParams({ csrf, preset: "Read-Only", decision: "approve" }),
    { cookie },
  );
  if (host === "[::1]") {
    const next = new URL(result.headers.location!);
    expect(next.origin).toBe(signIn.origin);
    result = await call("/callback?code=incremental&state=" + next.searchParams.get("state"), undefined, {
      cookie,
    });
  }
  expect(result.status).toBe(302);
  expect(result.headers.location!.startsWith(runtime + "&code=")).toBe(true);
  const returned = new URL(result.headers.location!).searchParams;
  expect(returned.get("state")).toBe(params.state);
  expect(returned.get("iss")).toBe(c.PUBLIC_BASE_URL);
  const redeem = (redirect_uri: string, code_verifier = verifier) =>
    call(
      "/token",
      new URLSearchParams({
        grant_type: "authorization_code",
        client_id: client,
        redirect_uri,
        code_verifier,
        code: returned.get("code")!,
      }),
    );
  for (const bad of [registered, runtime.replace(":49152", ":49153"), runtime.replace("%20", "+")]) {
    expect(await redeem(bad)).toMatchObject({ status: 400, body: '{"error":"invalid_grant"}' });
  }
  expect((await redeem(runtime, "x".repeat(43))).status).toBe(400);
  expect((await redeem(runtime)).status).toBe(200);
  expect((await redeem(runtime)).status).toBe(400);
});

const base = "http://127.0.0.1";
const local = base + "/cb";
const dynamic = base + ":49152/cb";

test.each([
  [local, base + ":0/cb"],
  [base + ":0/cb", base + ":0/cb"],
  [local, base + ":049152/cb"],
  [local, base + ":80/cb"],
  [local, base + ":65536/cb"],
  [local, "http://127.1:49152/cb"],
  [local, "http://127.0.0.2:49152/cb"],
  [local, "http://user@127.0.0.1:49152/cb"],
  [local, "http://[::1]:49152/cb"],
  ["http://[::1]/cb", "http://[0:0:0:0:0:0:0:1]:49152/cb"],
  ["http://localhost/cb", "http://localhost:49152/cb"],
  ["https://127.0.0.1/cb", "https://127.0.0.1:49152/cb"],
  ["app.example://127.0.0.1/cb", "app.example://127.0.0.1:49152/cb"],
  [base + ":49153/cb", dynamic],
  [dynamic, local],
  [local, dynamic + "/"],
  [local, dynamic + "#fragment"],
  [local, base + ":49152/%63b"],
  [base + "/%63b", dynamic],
  [local, dynamic + "?x=1"],
  [local + "?x=1", dynamic],
  [local + "?a=1&b=2", dynamic + "?b=2&a=1"],
  [local + "?x=%2f", dynamic + "?x=%2F"],
  [local + "?x=a%20b", dynamic + "?x=a+b"],
  [local + "?state=abc", dynamic + "?state=abc"],
])("CIMD rejects %s -> %s before sign-in", async (registered, requested) => {
  const { call, db, resolver } = await setup({ PRIVATE_REDIRECT_SCHEMES: "app.example" });
  resolver.mockResolvedValueOnce({ client_id: client, redirect_uris: [registered] });
  const reply = await call(authorize(requested));
  expect(reply.status).toBe(400);
  expect(reply.headers.location).toBeUndefined();
  expect(db.calls).toBe(0);
});

test("CIMD preserves exact fixed-port and localhost registrations", async () => {
  const { call, resolver } = await setup();
  for (const uri of [local, dynamic, "http://localhost:49152/cb", "https://127.0.0.1:49152/cb"]) {
    resolver.mockResolvedValueOnce({ client_id: client, redirect_uris: [uri] });
    expect((await call(authorize(uri))).status).toBe(302);
  }
});

test("a web redirect does not display the loopback warning", async () => {
  const { begin } = await setup();
  const { page } = await begin();
  expect(page.body).not.toMatch(/loopback|which app is listening/);
});

test("CIMD policy denies an unlisted client before metadata lookup", async () => {
  const { call, resolver, db } = await setup({ ALLOWED_CIMD_CLIENTS: "https://other.example.org/app" });
  resolver.mockRestore();
  const lookup = vi.spyOn(dns, "lookup").mockRejectedValue(new Error());
  const reply = await call(authorize(dynamic));
  expect(reply.status).toBe(400);
  expect(reply.headers.location).toBeUndefined();
  expect(lookup).not.toHaveBeenCalled();
  expect(db.calls).toBe(0);
});

test("sealed dynamic registrations always require an exact redirect", async () => {
  const { call, resolver, db } = await setup({ ALLOW_DCR: "true" });
  const register = (uri: string) => call("/register", JSON.stringify({ redirect_uris: [uri] }));
  expect((await register(base + ":0/cb")).status).toBe(400);
  const { client_id } = JSON.parse((await register(local)).body);
  const reply = await call(authorize(dynamic, client_id));
  expect(reply.status).toBe(400);
  expect(reply.headers.location).toBeUndefined();
  expect((await call(authorize(local, client_id))).status).toBe(302);
  expect(resolver).not.toHaveBeenCalled();
  expect(db.calls).toBe(0);
});
