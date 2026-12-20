import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import test from "node:test";
import { URL } from "node:url";
import { exportJWK, generateKeyPair, SignJWT } from "jose";
import worker from "./index.ts";

const env = {
  BACKEND_OIDC_ISSUER: "https://oidc.cloudflare.com/accounts/" + "a".repeat(32),
  BACKEND_OIDC_SUBJECT: "worker:gateway",
  TENANT_ID: crypto.randomUUID(),
  INVITED_OID: crypto.randomUUID(),
  BROKER_APP_ID: crypto.randomUUID(),
  BACKEND_APP_ID: crypto.randomUUID(),
};
const authority = `https://login.microsoftonline.com/${env.TENANT_ID}`;
const now = Math.floor(Date.now() / 1000);
const claims = {
  iss: `${authority}/v2.0`, aud: env.BACKEND_APP_ID, azp: env.BROKER_APP_ID,
  tid: env.TENANT_ID, oid: env.INVITED_OID, sub: "subject", acct: 0, ver: "2.0",
  iat: now, nbf: now, exp: now + 600, scp: "Fixture.Read",
};
const { privateKey, publicKey } = await generateKeyPair("RS256");
function sign(changes = {}, key = privateKey) {
  return new SignJWT({ ...claims, ...changes }).setProtectedHeader({ alg: "RS256", kid: "fixture" }).sign(key);
}

const gateway = await generateKeyPair("RS256");
const gatewayKeys = { keys: [{ ...await exportJWK(gateway.publicKey), kid: "gateway" }] };
const gatewayUrl = env.BACKEND_OIDC_ISSUER + "/.well-known/jwks.json";
const gatewayClaims = {
  iss: env.BACKEND_OIDC_ISSUER, sub: env.BACKEND_OIDC_SUBJECT, aud: "urn:entra-mcp-example:fixture",
  iat: now, nbf: now, exp: now + 300, jti: crypto.randomUUID(), execution: "deployed",
};
function assertion(changes = {}, key = gateway.privateKey) {
  return new SignJWT({ ...gatewayClaims, ...changes }).setProtectedHeader({ alg: "RS256", kid: "gateway" }).sign(key);
}
const identity = await assertion();

const read = '{"jsonrpc":"2.0","id":1,"method":"tools/call","params":{"name":"fixture_read","arguments":{"target":"sample"}}}';
const write = read.replace("fixture_read", "fixture_write").replace('"sample"', '"sample","value":"probe"');
const url = "https://backend.invalid/mcp";
const binding = { props: { gateway: "entra-mcp-example" } };
function post(token: string, body = read, destination = url) {
  return new Request(destination, {
    method: "POST", body,
    headers: {
      "x-entra-mcp-identity": identity,
      "content-type": "application/json", "content-length": String(body.length),
      accept: "application/json, text/event-stream", authorization: `Bearer ${token}`,
      "mcp-protocol-version": "2025-11-25", "x-entra-mcp-contract": "fixture-v2",
    },
  });
}

test("only the private binding serves the pinned fixture contract", async t => {
  const network = t.mock.method(globalThis, "fetch", () => { throw new Error("unexpected request"); });
  const config = JSON.parse(readFileSync(new URL("./wrangler.jsonc", import.meta.url), "utf8"));
  assert.equal(config.workers_dev, false);
  assert.equal(config.preview_urls, false);
  assert.deepEqual(config.routes, []);
  assert.equal(config.route, undefined);

  const token = await sign();
  for (const ctx of [{}, { props: { gateway: "sibling" } }]) {
    assert.equal((await worker.fetch(post(token), env, ctx)).status, 403);
  }
  for (const request of [
    new Request(url), post(token, read, url + "?target=sample"), post(token, read, url + "/other"),
    post(token, read, "https://other.invalid/mcp"), post(token, "[" + read + "]"),
    post(token, read.replace("sample", "other!")), post(token, write.replace("probe", "other")),
    post(token, read.replace("fixture_read", "unknown_tool")), post(token, read.replace("call", "list")),
    post(token, read.replace('"sample"', '"other","target":"sample"')),
  ]) assert.ok((await worker.fetch(request, env, binding)).status >= 400);
  const legacy = post(token);
  legacy.headers.set("x-entra-mcp-contract", "fixture-v1");
  assert.equal((await worker.fetch(legacy, env, binding)).status, 400);
  for (const header of ["x-entra-mcp-contract", "mcp-protocol-version", "accept", "content-type", "authorization"]) {
    const request = post(token);
    request.headers.delete(header);
    assert.ok((await worker.fetch(request, env, binding)).status >= 400);
  }
  assert.equal((await worker.fetch(post(token), { ...env, TENANT_ID: "" }, binding)).status, 503);
  assert.equal(network.mock.callCount(), 0);
});

function streamed(token: string, body: ReadableStream<Uint8Array>) {
  const init = { method: "POST", headers: post(token).headers, body, duplex: "half" };
  return new Request(url, init);
}

test("a fixed deadline and the sample byte budget apply before authentication", { timeout: 2000 }, async t => {
  t.mock.timers.enable({ apis: ["setTimeout"] });
  const network = t.mock.method(globalThis, "fetch", () => { throw new Error("unexpected request"); });
  const token = await sign();
  const sample = new TextEncoder().encode(read);
  for (const chunks of [[], [sample], [new Uint8Array()], [sample, Uint8Array.of(0)]]) {
    let cancelled = false;
    const body = new ReadableStream<Uint8Array>({
      start(controller) { for (const chunk of chunks) controller.enqueue(chunk); },
      cancel() { cancelled = true; },
    });
    const pending = worker.fetch(streamed(token, body), env, binding);
    await Promise.resolve();
    await Promise.resolve();
    if (!chunks.length || (chunks.length === 1 && chunks[0] === sample)) {
      assert.equal(cancelled, false);
      t.mock.timers.tick(10_000);
    }
    assert.equal((await pending).status, 400);
    assert.equal(cancelled, true);
  }
  assert.equal(network.mock.callCount(), 0);
});

test("independently checks signed Entra delegated access for each call", async t => {
  const jwk = await exportJWK(publicKey);
  t.mock.method(globalThis, "fetch", async (target: string) => {
    if (target === gatewayUrl) return Response.json(gatewayKeys);
    assert.equal(target, `${authority}/discovery/v2.0/keys`);
    return Response.json({ keys: [{ ...jwk, kid: "fixture" }] });
  });
  const invoke = (token: string, body = read) => worker.fetch(post(token, body), env, binding);
  for (const [body, scp, text] of [
    [read, "Fixture.Read", "sample"],
    [write, "Fixture.Write", "simulated"],
    [read, "Fixture.Write Fixture.Read", "sample"],
  ] as const) {
    const response = await invoke(await sign({ scp }), body);
    assert.equal(response.status, 200);
    assert.equal(response.headers.get("content-type"), "application/json");
    assert.equal(await response.text(), JSON.stringify({ jsonrpc: "2.0", id: 1, result: { content: [{ type: "text", text }] } }));
  }

  const split = new ReadableStream<Uint8Array>({
    start(controller) {
      controller.enqueue(new TextEncoder().encode(read.slice(0, 3)));
      controller.enqueue(new TextEncoder().encode(read.slice(3)));
      controller.close();
    },
  });
  const response = await worker.fetch(streamed(await sign(), split), env, binding);
  assert.equal(response.status, 200);
  assert.equal(await response.text(), await (await invoke(await sign())).text());

  for (const changes of [
    { aud: "00000003-0000-0000-c000-000000000000" }, { aud: "https://graph.microsoft.com" },
    { aud: env.BROKER_APP_ID }, { aud: [env.BACKEND_APP_ID] }, { azp: crypto.randomUUID() },
    { tid: crypto.randomUUID() }, { oid: crypto.randomUUID() }, { sub: "" },
    { iss: "https://other.invalid" }, { ver: "1.0" }, { idtyp: "app" }, { acct: 1 }, { acct: undefined },
    { iat: now + 120 }, { iat: now - 0.5 }, { exp: now }, { nbf: now + 120 }, { exp: undefined }, { scp: undefined, roles: ["Fixture.Read"] },
    { scp: "Fixture.Read.All" }, { scp: "Fixture.Write" },
  ]) {
    const response = await invoke(await sign(changes));
    assert.ok([401, 403].includes(response.status));
    assert.equal(await response.text(), "");
  }
  assert.equal((await invoke(await sign(), write)).status, 403);
  assert.equal((await invoke("opaque-mcp-token")).status, 401);
  assert.equal((await invoke(await sign({}, (await generateKeyPair("RS256")).privateKey))).status, 401);
});

test("signing keys must permit the tenant issuer and tokens must name their key", async t => {
  const jwk = await exportJWK(publicKey);
  const login = "https://login.microsoftonline.com/";
  const issuers = new Map<string, string>();
  t.mock.method(globalThis, "fetch", async (url: string) =>
    url === gatewayUrl ? Response.json(gatewayKeys) : Response.json({ keys: [{ ...jwk, kid: "fixture", issuer: issuers.get(url) }] }));
  for (const issuer of ["exact", "{tenantid}", crypto.randomUUID()]) {
    const tid = crypto.randomUUID();
    const iss = login + tid + "/v2.0";
    issuers.set(login + tid + "/discovery/v2.0/keys", issuer === "exact" ? iss : login + issuer + "/v2.0");
    const invoke = (token: string) => worker.fetch(post(token), { ...env, TENANT_ID: tid }, binding);
    const result = await invoke(await sign({ tid, iss }));
    assert.equal(result.status, issuer === "exact" || issuer === "{tenantid}" ? 200 : 401);
    const unnamed = await new SignJWT({ ...claims, tid, iss }).setProtectedHeader({ alg: "RS256" }).sign(privateKey);
    assert.ok([401, 403].includes((await invoke(unnamed)).status));
  }
});

test("a valid delegated token and matching props still require a deployed gateway identity", async t => {
  const issuer = "https://oidc.cloudflare.com/accounts/" + "b".repeat(32);
  const pins = { ...env, BACKEND_OIDC_ISSUER: issuer };
  const network = t.mock.method(globalThis, "fetch", async (url: string, options: RequestInit) => {
    assert.equal(url, issuer + "/.well-known/jwks.json");
    assert.equal(options.redirect, "manual");
    return Response.json(gatewayKeys);
  });
  const token = await sign();
  async function denied(value?: string, config: Partial<typeof env> = {}) {
    const request = post(token);
    if (value) request.headers.set("x-entra-mcp-identity", value);
    else request.headers.delete("x-entra-mcp-identity");
    const response = await worker.fetch(request, { ...pins, ...config }, binding);
    assert.equal(response.status, 403);
    assert.equal(await response.text(), "");
  }
  await denied();
  await denied(identity, { BACKEND_OIDC_ISSUER: undefined });
  await denied(identity, { BACKEND_OIDC_SUBJECT: undefined });
  await denied(identity, { BACKEND_OIDC_SUBJECT: "worker:gateway:preview:id" });
  await denied(identity, { BACKEND_OIDC_ISSUER: "https://foreign.invalid" });
  assert.equal(network.mock.callCount(), 0);
  for (const changes of [
    { iss: env.BACKEND_OIDC_ISSUER }, { sub: "worker:sibling" }, { sub: "worker:gateway:preview:id" },
    { execution: "preview" }, { execution: undefined }, { aud: "api://AzureADTokenExchange" },
    { aud: [gatewayClaims.aud] }, { jti: undefined }, { nbf: undefined }, { nbf: now - 1 },
    { iat: now - 300, nbf: now - 300, exp: now }, { iat: now + 60, nbf: now + 60, exp: now + 360 },
    { exp: now + 301 },
  ]) await denied(await assertion({ iss: issuer, ...changes }));
  await denied(await assertion({ iss: issuer }, privateKey));
  assert.equal(network.mock.callCount(), 1);
});
