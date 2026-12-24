import assert from "node:assert/strict";
import { randomBytes } from "node:crypto";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import test from "node:test";
import { build } from "esbuild";
import { exportJWK, generateKeyPair, SignJWT } from "jose";
import { convertV4MiniflareOptions, Miniflare, Response } from "miniflare";

import { provider } from "@m365mcp/broker/test/provider.mjs";
import { digest, opaque } from "@m365mcp/broker/src/clients.ts";

const app = dirname(import.meta.dirname);
const fixture = resolve(app, "../backend");
const config = path => JSON.parse(readFileSync(resolve(path, "wrangler.jsonc"), "utf8"));
const gateway = config(app);
const backend = config(fixture);
const { ISSUER, ENTRA_CLIENT_ID, BACKEND_APP_ID } = gateway.vars;
const client_id = "https://chatgpt.com/oauth/codex/client.json";
const resource = ISSUER + "/mcp";
const check = ISSUER + "/clients/connection-check.json";
const scopes = ["Fixture.Read", "Fixture.Write"];

async function bundle(entry) {
  const { outputFiles, metafile } = await build({
    entryPoints: [entry], bundle: true, write: false, format: "esm", external: ["node:*"], metafile: true,
  });
  assert.ok(!Object.keys(metafile.inputs).some(path => /packages\/graph\/|apps\/m365\//.test(path)));
  return outputFiles[0].text;
}

async function connect(dispatch, microsoft, locale, pin = client_id) {
  const redirect_uri = pin === check ? "http://127.0.0.1:3000/callback" : "http://localhost:3000/callback";
  const send = (path, init) => dispatch(path, { ...init, headers: { ...init?.headers, "Accept-Language": locale } });
  const [readLabel, writeLabel, warning] = {
    en: ["Read the sample", "Simulate a write", "No data is changed."],
    es: ["Leer el ejemplo", "Simular una escritura", "No se modifica ningún dato."],
    ja: ["サンプルを読み取る", "書き込みをシミュレートする", "データは変更されません。"],
  }[locale];
  const code_verifier = opaque();
  const params = new URLSearchParams({
    resource, client_id: pin, redirect_uri, state: "client-state", scope: "mcp", response_type: "code",
    code_challenge_method: "S256", code_challenge: digest(code_verifier),
  });
  const cookie = res => res.headers.getSetCookie()[0].split(";")[0];
  async function allow(page) {
    assert.equal(page.status, 200);
    const html = await page.text();
    assert.ok(html.includes(" · Sample Workspace</title>"));
    assert.equal(html.includes("Connection check"), pin === check);
    assert.equal(html.includes("Codex"), pin === client_id);
    assert.ok(html.includes(`<html lang="${locale}"`));
    assert.ok(html.includes("Example Cooperative") && html.includes(readLabel));
    assert.ok(html.includes(writeLabel) && html.includes(warning));
    const csrf = html.match(/name="csrf" value="([^"]+)"/)[1];
    const body = new URLSearchParams({ csrf, decision: "allow", choice: html.match(/<input type="radio" name="choice" value="([^"]+)" checked>/)[1] });
    return send("/oauth/consent", { method: "POST", headers: { Cookie: cookie(page), Origin: ISSUER }, body });
  }
  async function callback(response) {
    assert.equal(response.status, 303);
    const url = new URL(microsoft.callback(response.headers.get("location")));
    assert.equal(url.origin, ISSUER);
    return send(url.pathname + url.search, { headers: { Cookie: cookie(response) } });
  }
  const start = await send("/authorize?" + params);
  const selection = await callback(start);
  const finish = await callback(await allow(selection));
  assert.equal(finish.status, 303);
  const code = new URL(finish.headers.get("location")).searchParams.get("code");
  const body = new URLSearchParams({ grant_type: "authorization_code", code, code_verifier, resource, client_id: pin, redirect_uri });
  const exchange = await send("/token", { method: "POST", body });
  assert.equal(exchange.status, 200);
  return exchange.json();
}

test("workerd orders standalone SQLite grants and dispatches through the private binding", async () => {
  const [service] = gateway.services;
  const [object] = gateway.durable_objects.bindings;
  const [oidc, proof] = gateway.oidc_tokens;
  assert.equal(gateway.workers_dev, false);
  assert.equal(gateway.preview_urls, false);
  assert.ok(gateway.compatibility_flags.includes("global_fetch_strictly_public"));
  assert.equal(service.service, backend.name);
  assert.deepEqual(oidc, { binding: "ENTRA_OIDC", alg: "RS256", audience: "api://AzureADTokenExchange" });
  assert.deepEqual(proof, { binding: "BACKEND_OIDC", alg: "RS256", audience: "urn:entra-mcp-example:fixture" });
  assert.deepEqual(gateway.migrations[0].new_sqlite_classes, [object.class_name]);
  const { privateKey, publicKey } = await generateKeyPair("RS256");
  const jwk = await exportJWK(publicKey);
  const tenant = crypto.randomUUID();
  const oid = crypto.randomUUID();
  const authority = "https://login.microsoftonline.com/" + tenant;
  const now = Math.floor(Date.now() / 1000);
  const mint = (scp) => new SignJWT({
    iss: authority + "/v2.0", azp: ENTRA_CLIENT_ID, sub: "test", oid, tid: tenant, acct: 0, ver: "2.0",
    iat: now, nbf: now, exp: now + 600, aud: BACKEND_APP_ID, scp,
  }).setProtectedHeader({ alg: "RS256", kid: "fixture" }).sign(privateKey);
  const token = await mint("Fixture.Read");
  const signing = await generateKeyPair("RS256", { modulusLength: 3072 });
  const workerKey = { ...await exportJWK(signing.publicKey), kid: "worker" };
  const microsoft = provider(null, { tid: tenant, oid, clientId: ENTRA_CLIENT_ID });
  const { ENTRA_OIDC_ISSUER: issuer, ENTRA_OIDC_SUBJECT: subject } = microsoft.pins;
  const assertion = (sub = subject, execution = "deployed") => new SignJWT({
    iss: issuer, sub, execution, aud: proof.audience, jti: crypto.randomUUID(), iat: now, nbf: now, exp: now + 300,
  }).setProtectedHeader({ alg: "RS256", kid: workerKey.kid }).sign(signing.privateKey);
  const policy = {
    label: "Example Cooperative", invited: [oid], scopes,
  };
  microsoft.beforeToken = async body => {
    const scope = body.get("scope").split(" ").filter(s => s.startsWith("api://")).map(s => s.split("/").at(-1)).join(" ");
    microsoft.fields = { access_token: await mint(scope || "Fixture.Read"), scope, expires_in: 600 };
  };
  const issuerWorker = (name, issue) => ({
    name, compatibilityDate: gateway.compatibility_date, modules: true,
    script: `import { WorkerEntrypoint } from "cloudflare:workers";
      export default class extends WorkerEntrypoint {
        async getToken() { return (await this.env.ISSUE.fetch("https://fixture.invalid/")).text(); }
      }`,
    serviceBindings: { ISSUE: async () => new Response(await issue()) },
  });
  let issued = 0;
  const runtime = new Miniflare(convertV4MiniflareOptions({
    cf: false, host: "127.0.0.1",
    workers: [{
      name: gateway.name, compatibilityDate: gateway.compatibility_date, modules: true,
      compatibilityFlags: gateway.compatibility_flags,
      script: await bundle(resolve(app, gateway.main)),
      bindings: {
        ...gateway.vars, ...microsoft.pins,
        BROKER_POLICY: JSON.stringify({ version: "test", tenants: { [tenant]: policy } }),
        BROKER_KEYS: JSON.stringify({ active: "test", keys: { test: randomBytes(32).toString("base64url") } }),
      },
      durableObjects: { [object.name]: { className: object.class_name, useSQLite: true } },
      serviceBindings: {
        [service.binding]: { name: service.service, props: service.props },
        [oidc.binding]: "oidc", [proof.binding]: "proof",
      },
      async outboundService(request) {
        const response = await microsoft.fetch(request);
        return new Response(await response.text(), { status: response.status, headers: { "Content-Type": "application/json" } });
      },
    }, issuerWorker("oidc", () => microsoft.assertion.getToken()), issuerWorker("proof", () => {
      issued++;
      return assertion();
    }), {
      name: "sibling", compatibilityDate: gateway.compatibility_date, modules: true,
      script: `export default {
        async fetch(request, env) {
          const headers = new Headers({
            "Authorization": request.headers.get("Authorization"), "Content-Type": "application/json",
            "Accept": "application/json, text/event-stream", "MCP-Protocol-Version": "2025-11-25",
            "X-Entra-Mcp-Contract": "fixture-v2",
          });
          const proof = request.headers.get("X-Entra-Mcp-Identity");
          if (proof) headers.set("X-Entra-Mcp-Identity", proof);
          return env.OTHER.fetch(new Request("https://backend.invalid/mcp", {
            method: "POST", headers, body: await request.text(), redirect: "manual",
          }));
        }
      }`,
      serviceBindings: { OTHER: { name: backend.name, props: service.props } },
    }, {
      name: backend.name, compatibilityDate: backend.compatibility_date, modules: true,
      script: await bundle(resolve(fixture, backend.main)),
      bindings: {
        TENANT_ID: tenant, INVITED_OID: oid, BROKER_APP_ID: ENTRA_CLIENT_ID, BACKEND_APP_ID,
        BACKEND_OIDC_ISSUER: issuer, BACKEND_OIDC_SUBJECT: subject,
      },
      outboundService(request) {
        if (request.url === issuer + "/.well-known/jwks.json") return Response.json({ keys: [workerKey] });
        assert.equal(request.url, authority + "/discovery/v2.0/keys");
        return Response.json({ keys: [{ ...jwk, kid: "fixture" }] });
      },
    }],
  }));
  try {
    const send = (path, init) => runtime.dispatchFetch(ISSUER + path, { ...init, redirect: "manual" });
    const call = (grant, name, args) => send("/mcp", {
      method: "POST", headers: {
        "Content-Type": "application/json", Authorization: "Bearer " + grant.access_token,
        "X-Entra-Mcp-Identity": "untrusted.caller.marker",
      },
      body: JSON.stringify({ jsonrpc: "2.0", id: 57, method: "tools/call", params: { name, arguments: args } }),
    });
    const read = grant => call(grant, "fixture_read", { target: "sample" });
    const write = grant => call(grant, "fixture_write", { target: "sample", value: "probe" });
    const metadata = await send("/.well-known/oauth-protected-resource/mcp");
    assert.equal((await metadata.json()).resource, resource);
    assert.equal((await read({ access_token: token })).status, 401);
    const reader = await connect(send, microsoft, "en");
    const writer = await connect(send, microsoft, "es");
    assert.equal((await (await send("/clients/connection-check.json")).json()).client_id, check);
    const operator = await connect(send, microsoft, "ja", check);
    const wrongClient = new URLSearchParams({ client_id, token: operator.refresh_token });
    assert.equal((await send("/revoke", { method: "POST", body: wrongClient })).status, 200);
    assert.deepEqual((await (await read(operator)).json()).result.content, [{ type: "text", text: "sample" }]);
    const revokeCheck = new URLSearchParams({ client_id: check, token: operator.refresh_token });
    assert.equal((await send("/revoke", { method: "POST", body: revokeCheck })).status, 200);
    assert.equal((await read(operator)).status, 401);
    assert.deepEqual((await (await read(reader)).json()).result.content, [{ type: "text", text: "sample" }]);
    assert.deepEqual((await (await write(writer)).json()).result.content, [{ type: "text", text: "simulated" }]);
    const refresh = new URLSearchParams({ client_id, resource, grant_type: "refresh_token", refresh_token: reader.refresh_token });
    const renewed = await (await send("/token", { method: "POST", body: refresh })).json();
    assert.equal(microsoft.calls.at(-1).get("grant_type"), "refresh_token");
    assert.equal(microsoft.calls.at(-1).get("scope"), "api://" + BACKEND_APP_ID + "/Fixture.Read api://" + BACKEND_APP_ID + "/Fixture.Write openid profile offline_access");
    assert.deepEqual((await (await read(renewed)).json()).result.content, [{ type: "text", text: "sample" }]);
    const revoke = new URLSearchParams({ client_id, token: writer.refresh_token });
    assert.equal((await send("/revoke", { method: "POST", body: revoke })).status, 200);
    assert.equal((await write(writer)).status, 401);
    assert.equal(issued, 4);
    const start = address => send("/authorize?" + new URLSearchParams({
      client_id: check, redirect_uri: "http://127.0.0.1:3000/callback", response_type: "code",
      code_challenge_method: "S256", code_challenge: digest("fixture"),
    }), { headers: { "CF-Connecting-IP": address } });
    for (let i = 0; i < 16; i++) assert.equal((await start("192.0.2.10")).status, 303);
    assert.equal((await start("192.0.2.10")).status, 400);
    assert.equal((await start("192.0.2.20")).status, 303);
    for (const [name, identity] of [
      [backend.name], ["sibling"], ["sibling", await assertion("worker:other")],
      ["sibling", await assertion(subject + ":preview:test", "preview")],
      ["sibling", await assertion(subject, "preview")],
    ]) {
      const worker = await runtime.getWorker(name);
      const denied = await worker.fetch("https://backend.invalid/mcp", {
        method: "POST",
        headers: {
          Authorization: "Bearer " + token, "Content-Type": "application/json",
          Accept: "application/json, text/event-stream", "MCP-Protocol-Version": "2025-11-25",
          "X-Entra-Mcp-Contract": "fixture-v2",
          ...(identity ? { "X-Entra-Mcp-Identity": identity } : {}),
        },
        body: JSON.stringify({ jsonrpc: "2.0", id: 1, method: "tools/call",
          params: { name: "fixture_read", arguments: { target: "sample" } } }),
      });
      assert.equal(denied.status, 403, name + " denial with assertion " + Boolean(identity));
      assert.equal((await denied.text()).length, 0);
    }
  } finally {
    await runtime.dispose();
  }
});
