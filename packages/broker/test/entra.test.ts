import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { test, type TestContext } from "node:test";
import { exportJWK, generateKeyPair, jwtVerify, SignJWT } from "jose";
import {
  authorizeUrl, InteractionRequired, redeem, renew, type EntraConfig, type Leg,
} from "../src/entra.ts";

const login = "https://login.microsoftonline.com/";
const tid = "11111111-1111-1111-1111-111111111111";
const other = "22222222-2222-2222-2222-222222222222";
const oid = "33333333-3333-3333-3333-333333333333";
const clientId = "44444444-4444-4444-4444-444444444444";
const issuer = login + tid + "/v2.0";
const identity = { tid, oid, name: "Sample" };
const graph = "https://graph.microsoft.com";
const backend = "api://55555555-5555-5555-5555-555555555555";
const verifier = "v".repeat(43);
const challenge = createHash("sha256").update(verifier).digest("base64url");
const first: Leg = { state: "initial", nonce: "first", challenge, scopes: [] };
const second: Leg = { state: "delegated", nonce: "second", challenge, identity, scopes: ["User.Read", "Mail.Read"] };
const now = Math.floor(Date.now() / 1000);
const entra = await generateKeyPair("RS256");
const worker = await generateKeyPair("RS256");
const jwk = await exportJWK(entra.publicKey);
const federation = {
  iss: "https://oidc.cloudflare.com/accounts/" + "a".repeat(32),
  sub: "worker:production", execution: "deployed", iat: now, nbf: now,
  aud: "api://AzureADTokenExchange",
  exp: now + 300,
};
const failure = { message: "Entra authorization failed" };

function fixture(t: TestContext, audience = graph) {
  const reviewed = audience === graph ? ["User.Read", "Mail.Read", "Calendars.Read"] : ["Fixture.Read", "Fixture.Write"];
  const calls: { url: string; body: URLSearchParams; redirect?: string }[] = [];
  const keyRequests: string[] = [];
  const claims: Record<string, unknown> = {};
  const fields: Record<string, unknown> = {};
  const provider = {
    status: 200,
    claims, fields,
    kid: "valid",
    signer: entra.privateKey,
    assertion: { ...federation },
    issued: 0,
  };
  const config: EntraConfig = {
    audience, clientId, redirectUri: "https://server.example/oauth/callback",
    tenants: { [tid]: reviewed, [other]: reviewed },
    assertionIssuer: federation.iss, assertionSubject: federation.sub,
    assertion: { getToken() {
      provider.issued++;
      return new SignJWT(provider.assertion).setProtectedHeader({ alg: "RS256", kid: "worker" })
        .setJti(crypto.randomUUID()).sign(worker.privateKey);
    } },
  };
  t.mock.method(globalThis, "fetch", async (url: string, init: RequestInit) => {
    if (init.method === "GET") {
      keyRequests.push(url);
      return Response.json({ keys: [
        { ...jwk, kid: "valid", issuer: login + "{tenantid}/v2.0" },
        { ...jwk, kid: "foreign", issuer: login + other + "/v2.0" },
      ] });
    }
    const body = init.body;
    assert.ok(body instanceof URLSearchParams);
    calls.push({ url, body, redirect: init.redirect });
    try {
      await jwtVerify(body.get("client_assertion") ?? "", worker.publicKey, {
        algorithms: ["RS256"], audience: federation.aud, issuer: federation.iss, subject: federation.sub,
      });
    } catch {
      return Response.json({ error: "invalid_client", error_description: "private" }, { status: 401 });
    }
    const id_token = await new SignJWT({
      tid, oid, iss: issuer, aud: clientId, sub: "subject", acct: 0, name: identity.name,
      nonce: second.nonce, iat: now, exp: now + 3600, ...provider.claims,
    }).setProtectedHeader({ alg: "RS256", kid: provider.kid }).sign(provider.signer);
    return Response.json({
      id_token, token_type: "Bearer", access_token: "opaque-access", refresh_token: "refresh",
      expires_in: 3600, scope: body.get("scope"),
      ...provider.fields,
    }, { status: provider.status });
  });
  return { config, provider, calls, keyRequests };
}

test("OIDC sign-in discards tokens and pins the next leg without identity hints", async t => {
  const { config, calls, provider } = fixture(t);
  const url = new URL(authorizeUrl(config, first));
  assert.equal(url.origin + url.pathname, login + "organizations/oauth2/v2.0/authorize");
  assert.deepEqual(Object.fromEntries(url.searchParams), {
    client_id: clientId, redirect_uri: config.redirectUri, response_type: "code", response_mode: "query",
    state: first.state, nonce: first.nonce, code_challenge: challenge, code_challenge_method: "S256",
    scope: "openid profile", prompt: "select_account",
  });
  provider.claims = { nonce: first.nonce, preferred_username: "sam@example.org" };
  assert.deepEqual(await redeem(config, first, "code", verifier, issuer), { identity: { ...identity, email: "sam@example.org" } });
  assert.equal(calls[0]?.url, login + "organizations/oauth2/v2.0/token");
  const next = new URL(authorizeUrl(config, second));
  assert.equal(next.origin + next.pathname, login + tid + "/oauth2/v2.0/authorize");
  assert.equal(next.searchParams.get("scope"), graph + "/User.Read " + graph + "/Mail.Read openid profile offline_access");
  assert.doesNotMatch(next.search, /Sample|33333333|login_hint|domain_hint/);
});

test("a second allowed organization gets its own authority, signing keys and reviewed ceiling", async t => {
  const { config, calls, provider, keyRequests } = fixture(t);
  const secondIdentity = { ...identity, tid: other };
  const alternate = { ...config, tenants: { ...config.tenants, [other]: ["Mail.Read"] } };
  const leg = { ...second, identity: secondIdentity, scopes: ["Mail.Read"] };
  provider.claims = { tid: other, iss: login + other + "/v2.0" };
  provider.fields.scope = "Mail.Read User.Read";
  await assert.rejects(redeem(alternate, leg, "code", verifier), failure);
  provider.fields.scope = "Mail.Read";
  const { credential } = await redeem(alternate, leg, "code", verifier);
  assert.ok(credential);
  await renew(alternate, secondIdentity, credential, leg.scopes);
  assert.deepEqual(keyRequests, [login + other + "/discovery/v2.0/keys"]);
  assert.ok(calls.every(call => call.url === login + other + "/oauth2/v2.0/token"));
});

test("invalid callback, PKCE, leg or resource never reaches Entra", async t => {
  const { config, calls, provider } = fixture(t);
  for (const redirectUri of ["http://server.example/oauth/callback", config.redirectUri + "?x", "https://u@host/oauth/callback"]) {
    assert.throws(() => authorizeUrl({ ...config, redirectUri }, first), failure);
  }
  for (const leg of [{ ...first, scopes: ["Mail.Read"] }, { ...second, scopes: [] }, { ...first, state: "" },
    { ...second, nonce: "" }, { ...second, scopes: [".default"] }, { ...second, scopes: ["Mail.Read Mail.Send"] },
    { ...second, identity: { ...identity, tid: "../common" } }]) {
    await assert.rejects(redeem(config, leg, "code", verifier), failure);
  }
  for (const iss of ["", issuer + "/x", login + other + "/v2.0", "https://other.example/" + tid + "/v2.0"]) {
    await assert.rejects(redeem(config, second, "code", verifier, iss), failure);
  }
  await assert.rejects(redeem(config, second, "code", "x".repeat(43)), failure);
  await assert.rejects(redeem(config, second, "", verifier), failure);
  assert.equal(calls.length, 0);
  assert.equal(provider.issued, 0);
});

test("only a correctly signed member in the expected tenant and account can redeem", async t => {
  const { config, provider } = fixture(t);
  const exchange = () => redeem(config, second, "code", verifier);
  for (const claims of [
    { acct: 1 }, { acct: undefined }, { acct: false }, { acct: "00" }, { idtyp: "app" }, { sub: "" },
    { oid: other }, { tid: other, iss: login + other + "/v2.0" }, { tid: oid }, { iss: issuer + "/" },
    { nonce: undefined }, { nonce: "wrong" }, { exp: now }, { iat: now + 600 }, { nbf: now + 600 },
    { aud: other }, { aud: [clientId, other] }, { azp: other },
  ]) {
    provider.claims = claims;
    await assert.rejects(exchange(), failure);
  }
  provider.claims = { nonce: first.nonce };
  await assert.rejects(redeem(config, first, "code", verifier, login + other + "/v2.0"), failure);
  provider.claims = { acct: "0", name: "a\u202eb", email: "member@example.org", preferred_username: "other@example.org" };
  assert.deepEqual((await exchange()).identity, { tid, oid, name: "", email: "member@example.org" });
  provider.kid = "foreign";
  await assert.rejects(exchange(), failure);
  provider.kid = "valid";
  provider.signer = worker.privateKey;
  await assert.rejects(exchange(), failure);
});

test("fresh assertions, opaque Graph access, narrowed refresh and rotation without inherited extras", async t => {
  const { config, calls, provider } = fixture(t);
  const before = Date.now();
  const { credential } = await redeem(config, second, "code", verifier);
  assert.ok(credential && credential.expiresAt >= before + 3600000 && credential.expiresAt <= Date.now() + 3600000);
  assert.equal(credential.accessToken, "opaque-access");
  assert.deepEqual(credential.scopes, second.scopes);
  provider.claims = { nonce: undefined };
  provider.fields = { refresh_token: "rotation", scope: "Mail.Read" };
  const narrowed = await renew(config, identity, credential, ["Mail.Read"]);
  assert.deepEqual(narrowed.scopes, ["Mail.Read"]);
  assert.equal(narrowed.refreshToken, "rotation");
  provider.fields.refresh_token = undefined;
  assert.equal((await renew(config, identity, narrowed, ["Mail.Read"])).refreshToken, "rotation");
  await assert.rejects(renew(config, identity, narrowed, ["User.Read"]), failure);
  assert.equal(calls.length, 3);
  assert.equal(provider.issued, 3);
  assert.equal(new Set(calls.map(c => c.body.get("client_assertion"))).size, 3);
  assert.equal(calls[0]?.body.get("code_verifier"), verifier);
  assert.equal(calls[0]?.body.get("redirect_uri"), config.redirectUri);
  assert.equal(calls[1]?.body.get("scope"), graph + "/Mail.Read openid profile offline_access");
  assert.equal(calls[2]?.body.get("refresh_token"), "rotation");
  for (const { url, body, redirect } of calls) {
    assert.equal(url, login + tid + "/oauth2/v2.0/token");
    assert.equal(redirect, "error");
    assert.equal(body.get("client_assertion_type"), "urn:ietf:params:oauth:client-assertion-type:jwt-bearer");
    for (const field of ["client_secret", "state", "nonce", "oid", "tid"]) assert.equal(body.has(field), false);
  }
});

test("a distinct backend accepts its own qualified and bare scopes only", async t => {
  const { config, calls, provider } = fixture(t, backend);
  const leg = { ...second, scopes: ["Fixture.Read"] };
  assert.throws(() => authorizeUrl(config, second), failure);
  const { credential } = await redeem(config, leg, "code", verifier);
  assert.ok(credential);
  assert.equal(calls[0]?.body.get("scope"), backend + "/Fixture.Read openid profile offline_access");
  provider.fields = { scope: "Fixture.Read" };
  assert.deepEqual((await renew(config, identity, credential, leg.scopes)).scopes, leg.scopes);
  for (const scope of ["Fixture.Read Fixture.Write", graph + "/Fixture.Read", "Fixture.Read User.Read", "Fixture.Write", undefined]) {
    provider.fields = { scope };
    await assert.rejects(renew(config, identity, credential, leg.scopes), InteractionRequired);
    await assert.rejects(redeem(config, leg, "code", verifier), failure);
  }
});

test("expired, partial, mismatched or malformed proof cannot renew a grant", async t => {
  const { config, provider } = fixture(t);
  const { credential } = await redeem(config, second, "code", verifier);
  assert.ok(credential);
  const refresh = () => renew(config, identity, credential, second.scopes);
  for (const claims of [{ oid: other }, { nonce: first.nonce }, { sub: "different" }, { sub: "different", acct: 1 }]) {
    provider.claims = claims;
    await assert.rejects(refresh(), failure);
  }
  provider.claims = {};
  for (const fields of [
    { expires_in: 0 }, { expires_in: 1.2 }, { token_type: "other" }, { access_token: "token\n" },
    { id_token: undefined }, { refresh_token: null },
  ]) {
    provider.fields = fields;
    await assert.rejects(refresh(), failure);
  }
});

for (const audience of [graph, backend]) {
  test("SF3 blocks unpinned or invalid Worker identities before every token POST for " + audience, async t => {
    const { config, calls, provider } = fixture(t, audience);
    const scopes = audience === graph ? second.scopes : ["Fixture.Read"];
    const leg = { ...second, scopes };
    const { credential } = await redeem(config, leg, "code", verifier);
    assert.ok(credential);
    calls.length = 0;
    const denied = async (settings: EntraConfig) => {
      await assert.rejects(redeem(settings, first, "code", verifier), failure);
      await assert.rejects(redeem(settings, leg, "code", verifier), failure);
      await assert.rejects(renew(settings, identity, credential, scopes), failure);
      assert.equal(calls.length, 0);
    };
    for (const pins of [
      { assertionIssuer: undefined }, { assertionSubject: undefined },
      { assertionIssuer: federation.iss + "/" }, { assertionSubject: federation.sub + ":preview:id" },
      { assertionIssuer: "https://other.example" }, { assertionSubject: "*" },
    ]) await denied({ ...config, ...pins });
    assert.equal(provider.issued, 1);
    for (const change of [
      { sub: "worker:sibling" }, { sub: federation.sub + ":preview:id" }, { execution: "preview" },
      { iss: "https://oidc.cloudflare.com/accounts/" + "b".repeat(32) },
      { aud: "other" }, { exp: now, iat: now - 300, nbf: now - 300 }, { nbf: now + 600 },
    ]) {
      provider.assertion = { ...federation, ...change };
      await denied(config);
    }
    const ec = await generateKeyPair("ES256");
    const wrong = await new SignJWT(federation).setJti(crypto.randomUUID())
      .setProtectedHeader({ alg: "ES256", kid: "worker" }).sign(ec.privateKey);
    provider.assertion = { ...federation };
    const truncated = (await config.assertion.getToken()).replace(/\.[^.]+$/, ".short");
    for (const token of ["", "malformed", wrong, truncated]) {
      await denied({ ...config, assertion: { getToken: async () => token } });
    }
    await denied({ ...config, assertion: { getToken: () => Promise.reject(new Error("private")) } });
  });
}

test("interaction errors are distinct from outages and never include provider details", async t => {
  const { config, provider } = fixture(t);
  const { credential } = await redeem(config, second, "code", verifier);
  assert.ok(credential);
  const refresh = () => renew(config, identity, credential, second.scopes);
  provider.status = 400;
  for (const error of ["invalid_grant", "consent_required", "interaction_required", "login_required"]) {
    provider.fields = { error, error_description: "private" };
    await assert.rejects(refresh(), error => error instanceof InteractionRequired && error.message === "");
  }
  for (const status of [200, 302, 429, 500]) {
    provider.status = status;
    await assert.rejects(refresh(), failure);
  }
});

test("only verified loss of membership or scope retires the prior authority", async t => {
  const { config, provider } = fixture(t);
  const { credential } = await redeem(config, second, "code", verifier);
  assert.ok(credential);
  const refresh = () => renew(config, identity, credential, second.scopes);
  for (const acct of [1, "1", undefined]) {
    provider.claims = { acct };
    await assert.rejects(refresh(), InteractionRequired);
  }
  provider.claims = {};
  for (const scope of [undefined, "User.Read", "Mail.Read User.Read Mail.Send", "User.Read " + backend + "/Mail.Read"]) {
    provider.fields = { scope };
    await assert.rejects(refresh(), InteractionRequired);
  }
  provider.claims = { acct: 1 };
  provider.signer = worker.privateKey;
  await assert.rejects(refresh(), failure);
});

test("the grant owner can stop refresh after the assertion arrives and before any fetch", async t => {
  const { config, provider, calls } = fixture(t);
  const { credential } = await redeem(config, second, "code", verifier);
  assert.ok(credential);
  const hold = Promise.withResolvers<void>();
  const get = config.assertion.getToken;
  config.assertion.getToken = async () => { await hold.promise; return get(); };
  let checked = 0;
  const pending = renew(config, identity, credential, second.scopes, () => {
    checked = provider.issued;
    throw new InteractionRequired();
  });
  assert.equal(checked, 0);
  hold.resolve();
  await assert.rejects(pending, failure);
  assert.equal(checked, 2);
  assert.equal(calls.length, 1);
  await renew(config, identity, credential, second.scopes, () => { checked = provider.issued; });
  assert.equal(checked, 3);
  assert.equal(calls.length, 2);
});
