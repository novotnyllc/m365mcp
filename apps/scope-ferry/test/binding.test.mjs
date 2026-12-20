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
const fixture = resolve(app, "../../scripts/fixtures/backend");
const config = path => JSON.parse(readFileSync(resolve(path, "wrangler.jsonc"), "utf8"));
const gateway = config(app);
const backend = config(fixture);
const { ISSUER, ENTRA_CLIENT_ID, BACKEND_APP_ID } = gateway.vars;
const client_id = "https://chatgpt.com/oauth/codex/client.json";
const resource = ISSUER + "/mcp";
const redirect_uri = "http://localhost:3000/callback";
const scopes = ["Fixture.Read", "Fixture.Write"];

async function bundle(entry) {
  const { outputFiles, metafile } = await build({
    entryPoints: [entry], bundle: true, write: false, format: "esm", external: ["node:*"], metafile: true,
  });
  assert.ok(!Object.keys(metafile.inputs).some(path => /packages\/graph\/|apps\/m365\//.test(path)));
  return outputFiles[0].text;
}

async function connect(dispatch, microsoft, choices, locale) {
  const send = (path, init) => dispatch(path, { ...init, headers: { ...init?.headers, "Accept-Language": locale } });
  const [startText, readLabel, writeLabel, warning] = {
    en: ["sample data", "Read the sample", "Simulate a write", "No data is changed."],
    es: ["datos de ejemplo", "Leer el ejemplo", "Simular una escritura", "No se modifica ningún dato."],
    ja: ["サンプルデータ", "サンプルを読み取る", "書き込みをシミュレートする", "データは変更されません。"],
  }[locale];
  const code_verifier = opaque();
  const params = new URLSearchParams({
    resource, client_id, redirect_uri, state: "client-state", scope: "mcp", response_type: "code",
    code_challenge_method: "S256", code_challenge: digest(code_verifier),
  });
  const cookie = res => res.headers.getSetCookie()[0].split(";")[0];
  async function allow(page, rights = []) {
    assert.equal(page.status, 200);
    const html = await page.text();
    assert.ok(html.includes(" · Sample Workspace</title>"));
    assert.ok(html.includes(`<html lang="${locale}"`));
    if (page === start) {
      assert.ok(html.includes(startText));
    } else {
      assert.ok(html.includes("Example Cooperative") && html.includes(readLabel));
      const showWrite = page === selection || choices.includes("fixture.write");
      assert.equal(html.includes(writeLabel), showWrite);
      assert.equal(html.includes(warning), showWrite);
    }
    const csrf = html.match(/name="csrf" value="([^"]+)"/)[1];
    const body = new URLSearchParams({ csrf, decision: "allow" });
    for (const right of rights) body.append("right", right);
    return send("/oauth/consent", { method: "POST", headers: { Cookie: cookie(page), Origin: ISSUER }, body });
  }
  async function callback(response) {
    assert.equal(response.status, 303);
    const url = new URL(microsoft.callback(response.headers.get("location")));
    assert.equal(url.origin, ISSUER);
    return send(url.pathname + url.search, { headers: { Cookie: cookie(response) } });
  }
  const start = await send("/authorize?" + params);
  const selection = await callback(await allow(start));
  const review = await allow(selection, choices);
  const finish = await callback(await allow(review));
  assert.equal(finish.status, 303);
  const code = new URL(finish.headers.get("location")).searchParams.get("code");
  const body = new URLSearchParams({ grant_type: "authorization_code", code, code_verifier, resource, client_id, redirect_uri });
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
  assert.equal(service.service, backend.name);
  assert.deepEqual(oidc, { binding: "ENTRA_OIDC", alg: "RS256", audience: "api://AzureADTokenExchange" });
  assert.deepEqual(proof, { binding: "BACKEND_OIDC", alg: "RS256", audience: "urn:scope-ferry:fixture" });
  assert.deepEqual(gateway.migrations[0].new_sqlite_classes, [object.class_name]);
  const { privateKey, publicKey } = await generateKeyPair("RS256");
  const jwk = await exportJWK(publicKey);
  const tenant = crypto.randomUUID();
  const oid = crypto.randomUUID();
  const authority = "https://login.microsoftonline.com/" + tenant;
  const now = Math.floor(Date.now() / 1000);
  const token = await new SignJWT({
    iss: authority + "/v2.0", azp: ENTRA_CLIENT_ID, sub: "test", oid, tid: tenant, acct: 0, ver: "2.0",
    iat: now, nbf: now, exp: now + 600, aud: BACKEND_APP_ID, scp: scopes.join(" "),
  }).setProtectedHeader({ alg: "RS256", kid: "fixture" }).sign(privateKey);
  const signing = await generateKeyPair("RS256", { modulusLength: 3072 });
  const workerKey = { ...await exportJWK(signing.publicKey), kid: "worker" };
  const issuer = "https://oidc.cloudflare.com/accounts/" + randomBytes(16).toString("hex");
  const subject = "worker:" + randomBytes(16).toString("hex");
  const assertion = (sub = subject, execution = "deployed") => new SignJWT({
    iss: issuer, sub, execution, aud: proof.audience, jti: crypto.randomUUID(), iat: now, nbf: now, exp: now + 300,
  }).setProtectedHeader({ alg: "RS256", kid: workerKey.kid }).sign(signing.privateKey);
  const policy = {
    label: "Example Cooperative", invited: [oid], approved: scopes, reviewed: scopes,
    rights: ["fixture.read", "fixture.write"],
  };
  const microsoft = provider(null, { tid: tenant, oid, clientId: ENTRA_CLIENT_ID });
  microsoft.fields = { access_token: token, scope: scopes.join(" "), expires_in: 600 };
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
        ...gateway.vars,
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
        return new Response(await response.text(), { status: response.status });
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
            "X-Scope-Ferry-Contract": "fixture-v2",
          });
          const proof = request.headers.get("X-Scope-Ferry-Identity");
          if (proof) headers.set("X-Scope-Ferry-Identity", proof);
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
        "X-Scope-Ferry-Identity": "untrusted.caller.marker",
      },
      body: JSON.stringify({ jsonrpc: "2.0", id: 57, method: "tools/call", params: { name, arguments: args } }),
    });
    const read = grant => call(grant, "fixture_read", { target: "sample" });
    const write = grant => call(grant, "fixture_write", { target: "sample", value: "probe" });
    const metadata = await send("/.well-known/oauth-protected-resource/mcp");
    assert.equal((await metadata.json()).resource, resource);
    assert.equal((await read({ access_token: token })).status, 401);
    const reader = await connect(send, microsoft, ["fixture.read"], "en");
    const writer = await connect(send, microsoft, policy.rights, "es");
    await connect(send, microsoft, policy.rights, "ja");
    assert.deepEqual((await (await read(reader)).json()).result.content, [{ type: "text", text: "sample" }]);
    assert.equal((await (await write(reader)).json()).error.code, -32602);
    assert.deepEqual((await (await write(writer)).json()).result.content, [{ type: "text", text: "simulated" }]);
    const refresh = new URLSearchParams({ client_id, resource, grant_type: "refresh_token", refresh_token: reader.refresh_token });
    const renewed = await (await send("/token", { method: "POST", body: refresh })).json();
    assert.equal(microsoft.calls.at(-1).get("grant_type"), "refresh_token");
    assert.equal(microsoft.calls.at(-1).get("scope"), "api://" + BACKEND_APP_ID + "/Fixture.Read openid profile offline_access");
    assert.deepEqual((await (await read(renewed)).json()).result.content, [{ type: "text", text: "sample" }]);
    assert.equal((await (await write(renewed)).json()).error.code, -32602);
    const revoke = new URLSearchParams({ client_id, token: writer.refresh_token });
    assert.equal((await send("/revoke", { method: "POST", body: revoke })).status, 200);
    assert.equal((await write(writer)).status, 401);
    assert.equal(issued, 3);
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
          "X-Scope-Ferry-Contract": "fixture-v2",
          ...(identity ? { "X-Scope-Ferry-Identity": identity } : {}),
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
