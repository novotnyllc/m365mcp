import { createLocalJWKSet, errors, exportJWK, generateKeyPair, SignJWT } from "jose";
import { afterEach, expect, test, vi } from "vitest";
import { env, tid, oid } from "./fixtures.ts";
import { pinned } from "./compact-fixture.ts";
import { parseConfig } from "../src/config.ts";
import { validate } from "../src/entra/id-token.ts";
import { resolveTenants } from "../src/entra/tenant-resolver.ts";
import { Entra, Interaction } from "../src/entra/oauth-client.ts";
import { clientAuth } from "../src/entra/client-auth.ts";
import { Denied, now, Unavailable } from "../src/store/types.ts";

const keys = await generateKeyPair("RS256");
const jwks = createLocalJWKSet({ keys: [await exportJWK(keys.publicKey)] });
const issuer = "https://login.microsoftonline.com/" + tid + "/v2.0";
const config = parseConfig(env);
const claims = { tid, oid, iss: issuer, aud: config.ENTRA_CLIENT_ID, nonce: "test", acct: 0, exp: now() + 300 };
function sign(overrides = {}) {
  return new SignJWT({ ...claims, ...overrides }).setProtectedHeader({ alg: "RS256" }).sign(keys.privateKey);
}
const allowed = (u: { tid: string }) => u.tid === tid;
afterEach(() => {
  vi.unstubAllGlobals();
});

test.each([
  { acct: 1 },
  { acct: undefined },
  { idtyp: "app" },
  { nonce: "wrong" },
  { exp: now() - 1 },
  { nbf: now() + 30 },
  { iss: "https://other.org" },
  { aud: "wrong" },
  { oid: "x" },
  { tid: oid, iss: issuer.replace(tid, oid), email: "admin@example.org" },
])("signed claim mismatch %#", async (override) => {
  await expect(validate(config, jwks, allowed, await sign(override), "test")).rejects.toThrow(Denied);
});
test.each([
  "organizations",
  "{tenantid}",
  "9188040d-6c67-4c5b-b112-36a304b66dad",
  "f8cdef31-a31e-4b4a-93e4-5f571e91255a",
])("bad issuer %s", async (id) => {
  vi.stubGlobal("fetch", async () => Response.json({ issuer: issuer.replace(tid, id) }));
  await expect(resolveTenants(config)).rejects.toThrow();
});
test("resolve subject-only domain to a specific immutable pair", async () => {
  vi.stubGlobal("fetch", async () => Response.json({ issuer }));
  const policy = await resolveTenants({
    ...config,
    ALLOWED_TENANTS: [],
    ALLOWED_SUBJECTS: ["example.org/" + oid],
  });
  expect(policy({ tid, oid })).toBe(true);
  expect(policy({ tid, oid: tid })).toBe(false);
});
test("managed identity assertion uses exchange audience and is cached", async () => {
  const getToken = vi.fn(async () => ({ token: "assertion", expiresOnTimestamp: Date.now() + 600000 }));
  const auth = clientAuth(config, { getToken });
  expect(await auth()).toEqual({
    client_assertion: "assertion",
    client_assertion_type: "urn:ietf:params:oauth:client-assertion-type:jwt-bearer",
  });
  await auth();
  expect(getToken).toHaveBeenCalledTimes(1);
  expect(getToken.mock.calls[0]).toContain("api://AzureADTokenExchange/.default");
});
const client = new Entra(config, jwks, allowed, false, async () => ({ client_secret: "secret" }));
test("validate issuer when provided or supported, accept only validated ID tokens", async () => {
  const id_token = await sign();
  vi.stubGlobal("fetch", async () =>
    Response.json({ id_token, access_token: "a", expires_in: 3600, refresh_token: "r" }),
  );
  expect((await client.exchange("code", "pkce", "test", null)).tid).toBe(tid);
  await expect(client.exchange("code", "pkce", "test", "wrong")).rejects.toThrow(Denied);
  const required = new Entra(config, jwks, allowed, true, async () => ({ client_secret: "secret" }));
  await expect(required.exchange("code", "pkce", "test", null)).rejects.toThrow(Denied);
  expect((await required.exchange("code", "pkce", "test", issuer)).oid).toBe(oid);
});
test("refresh uses resource first, verifies fresh identity without nonce", async () => {
  let id_token: string | undefined = await sign({ nonce: undefined });
  const request = vi.fn(async (_url: string, _init: RequestInit) =>
    Response.json({
      id_token: String(_init.body).includes("+profile+") ? id_token : await sign({ oid: undefined }),
      access_token: "a",
      expires_in: 600,
      refresh_token: "r2",
    }),
  );
  vi.stubGlobal("fetch", request);
  const refresh = () => client.refresh({ tid, oid }, "r", ["api://custom/test"]);
  expect((await refresh()).refresh).toBe("r2");
  expect(String(request.mock.calls[0]![1].body)).toContain(
    "scope=api%3A%2F%2Fcustom%2Ftest+openid+profile+offline_access",
  );
  id_token = await sign({ oid: tid });
  await expect(refresh()).rejects.toThrow(Denied);
  id_token = undefined;
  await expect(refresh()).rejects.toThrow(Unavailable);
});
test.each(["{}", "null", "not json", "[]", '{"id_token":""}'])("malformed Entra payload %# is transient", async (body) => {
  vi.stubGlobal("fetch", async () => new Response(body));
  await expect(client.refresh({ tid, oid }, "r", ["s"])).rejects.toThrow(Unavailable);
});
test("missing signing keys during rollover do not revoke the grant", async () => {
  const missing = createLocalJWKSet({ keys: [] });
  await expect(validate(config, missing, allowed, await sign())).rejects.toThrow(Unavailable);
});
test.each([new errors.JWKSInvalid(), new errors.JWKSMultipleMatchingKeys(), new errors.JWKInvalid()])(
  "signing key resolution failure $code is transient",
  async (error) => {
    const unavailable = async () => {
      throw error;
    };
    await expect(validate(config, unavailable, allowed, await sign())).rejects.toThrow(Unavailable);
  },
);
test("a signature mismatch still invalidates the grant", async () => {
  const other = await generateKeyPair("RS256");
  const wrong = createLocalJWKSet({ keys: [await exportJWK(other.publicKey)] });
  await expect(validate(config, wrong, allowed, await sign())).rejects.toThrow(Denied);
});
test.each(["invalid_grant", "interaction_required", "consent_required", "temporary"])(
  "refresh handling %s",
  async (error) => {
    vi.stubGlobal("fetch", async () =>
      Response.json({ error, claims: "test" }, { status: error === "temporary" ? 503 : 400 }),
    );
    await expect(client.refresh({ tid, oid }, "r", ["s"])).rejects.toThrow(
      error === "temporary" ? Unavailable : Denied,
    );
    await expect(client.refresh({ tid, oid }, "r", ["s"], true)).rejects.toThrow(
      error.endsWith("_required") ? Interaction : error === "temporary" ? Unavailable : Denied,
    );
  },
);
test("consent_required suberror only starts an interactive flow during consent", async () => {
  vi.stubGlobal("fetch", async () =>
    Response.json(
      { error: "invalid_grant", suberror: "consent_required", error_codes: [65001], claims: "test" },
      { status: 400 },
    ),
  );
  await expect(client.refresh({ tid, oid }, "r", ["s"])).rejects.toThrow(Denied);
  await expect(client.refresh({ tid, oid }, "r", ["s"], true)).rejects.toThrow(Interaction);
});
test("incremental consent requests the profile claim needed to establish the same oid", async () => {
  const { url, nonce } = client.authorize(["read"]);
  const scope = url.searchParams.get("scope")!;
  const id_token = await sign({ nonce, oid: scope.split(" ").includes("profile") ? oid : undefined });
  vi.stubGlobal("fetch", async () =>
    Response.json({ id_token, access_token: "a", refresh_token: "r", expires_in: 600 }),
  );
  expect((await client.exchange("code", "verifier", nonce, null)).oid).toBe(oid);
});

test("tenant discovery resolves independent domains with bounded concurrency", async () => {
  let active = 0, peak = 0;
  vi.stubGlobal("fetch", async () => {
    peak = Math.max(++active, peak);
    await Promise.resolve();
    active--;
    return Response.json({ issuer });
  });
  const domains = Array.from({ length: 9 }, (_, i) => "example" + i + ".test");
  const allowed = await resolveTenants({ ...config, ALLOWED_TENANTS: domains });
  expect(allowed({ tid, oid })).toBe(true);
  expect(peak).toBe(4);
});

test.each(["Mail.Send", null])("action challenge and signed authentication time are required for %s", async scope => {
  const actionClient = new Entra(parseConfig({ ...env, ...pinned }), jwks, allowed, false, async () => ({ client_secret: "secret" }));
  const started = now();
  const clock = vi.spyOn(Date, "now").mockReturnValue(started * 1000);
  try {
    const { url, nonce, verifier } = actionClient.authorizeAction(scope);
    let id_token = "";
    vi.stubGlobal("fetch", async () => Response.json({
      id_token, scope: scope ?? "openid profile", access_token: "a", expires_in: 600,
    }));
    const exchange = (start = started) =>
      actionClient.exchangeAction("code", verifier, nonce, issuer, scope, start);
    const token = (auth_time: unknown) => sign({ nonce, auth_time, exp: started + 900 });
    for (const time of [undefined, null, true, String(started), [started], 0, -1, started + 0.25,
      started - 1, started + 1, Number.MAX_SAFE_INTEGER, started - 301]) {
      id_token = await token(time);
      await expect(exchange()).rejects.toThrow(Denied);
    }
    id_token = await token(started);
    await expect(exchange()).resolves.toMatchObject({ tid, oid });
    await expect(exchange(Number.NaN)).rejects.toThrow(Denied);
    await expect(exchange(started + 1)).rejects.toThrow(Denied);
    clock.mockReturnValue((started + 299) * 1000);
    await expect(exchange()).resolves.toMatchObject({ tid, oid });
    id_token = await token(started + 20);
    await expect(exchange()).resolves.toMatchObject({ tid, oid });
    clock.mockReturnValue((started + 300) * 1000);
    await expect(exchange()).rejects.toThrow(Denied);
    expect(url.searchParams.getAll("prompt")).toEqual(["login"]);
    expect(url.searchParams.getAll("max_age")).toEqual(["0"]);
    expect(client.authorize().url.searchParams.has("max_age")).toBe(false);
    expect(client.authorize(["Mail.Send"]).url.searchParams.has("prompt")).toBe(false);
  } finally {
    clock.mockRestore();
  }
});
