import { createRemoteJWKSet, customFetch, jwtVerify } from "jose";

interface Env {
  BACKEND_OIDC_ISSUER?: string;
  BACKEND_OIDC_SUBJECT?: string;
  TENANT_ID: string;
  INVITED_OID: string;
  BROKER_APP_ID: string;
  BACKEND_APP_ID: string;
}

const guid = /^[a-f0-9]{8}-(?:[a-f0-9]{4}-){3}[a-f0-9]{12}$/;
const graph = "00000003-0000-0000-c000-000000000000";
const keySets = new Map<string, ReturnType<typeof createRemoteJWKSet>>();

async function gatewayIdentity(token: string | null, env: Env) {
  const { BACKEND_OIDC_ISSUER: issuer, BACKEND_OIDC_SUBJECT: subject } = env;
  if (!token || token.length > 16384 ||
      typeof issuer !== "string" || !/^https:\/\/oidc\.cloudflare\.com\/accounts\/[a-f0-9]{32}$/.test(issuer) ||
      typeof subject !== "string" || !/^worker:[a-zA-Z0-9_-]{1,128}$/.test(subject)) return false;

  let keys = keySets.get(issuer);
  if (!keys) {
    keys = createRemoteJWKSet(new URL(`${issuer}/.well-known/jwks.json`));
    keySets.set(issuer, keys);
  }
  const audience = "urn:scope-ferry:fixture";
  const { payload, protectedHeader } = await jwtVerify(token, keys, {
    algorithms: ["RS256"], issuer, subject, audience, requiredClaims: ["iat", "nbf", "exp", "jti"],
  });
  const { iat, nbf, exp, jti } = payload;
  return typeof protectedHeader.kid === "string" && /^[!-~]+$/.test(protectedHeader.kid) &&
    payload.aud === audience && payload.execution === "deployed" &&
    typeof iat === "number" && Number.isSafeInteger(iat) && nbf === iat && exp === iat + 300 &&
    typeof jti === "string" && guid.test(jti);
}

async function authorized(token: string, env: Env, scope: string) {
  const authority = `https://login.microsoftonline.com/${env.TENANT_ID}`;
  const issuer = `${authority}/v2.0`;
  let keys = keySets.get(authority);
  if (!keys) {
    keys = createRemoteJWKSet(new URL(`${authority}/discovery/v2.0/keys`), {
      // Entra may restrict individual signing keys to a particular issuer.
      [customFetch]: async (url, options) => {
        const response = await fetch(url, options);
        if (response.status !== 200) return response;
        const jwks: unknown = await response.json();
        if (!jwks || typeof jwks !== "object" || !("keys" in jwks) || !Array.isArray(jwks.keys)) {
          throw new Error("Invalid key set");
        }
        return Response.json({ keys: jwks.keys.filter((key: unknown) =>
          key && typeof key === "object" && !Array.isArray(key) && (!("issuer" in key) ||
            key.issuer === issuer || key.issuer === "https://login.microsoftonline.com/{tenantid}/v2.0")) });
      },
    });
    keySets.set(authority, keys);
  }
  const { payload, protectedHeader } = await jwtVerify(token, keys, {
    algorithms: ["RS256"],
    issuer,
    audience: env.BACKEND_APP_ID,
    requiredClaims: ["iat", "nbf", "exp"],
  });
  return typeof protectedHeader.kid === "string" && /^[!-~]+$/.test(protectedHeader.kid) &&
    typeof payload.iat === "number" && Number.isSafeInteger(payload.iat) && payload.iat <= Date.now() / 1000 &&
    payload.ver === "2.0" && payload.aud === env.BACKEND_APP_ID &&
    payload.azp === env.BROKER_APP_ID && payload.tid === env.TENANT_ID &&
    payload.oid === env.INVITED_OID && (payload.acct === 0 || payload.acct === "0") &&
    typeof payload.sub === "string" && payload.sub.trim() !== "" &&
    (payload.idtyp === undefined || payload.idtyp === "user") &&
    typeof payload.scp === "string" && payload.scp.split(" ").includes(scope);
}

// The gateway serializes two fixed calls. Byte equality also rejects duplicate keys.
const calls = [
  { name: "fixture_read", args: { target: "sample" }, scope: "Fixture.Read", text: "sample" },
  { name: "fixture_write", args: { target: "sample", value: "probe" }, scope: "Fixture.Write", text: "simulated" },
].map(({ name, args, scope, text }) => ({
  body: JSON.stringify({ jsonrpc: "2.0", id: 1, method: "tools/call", params: { name, arguments: args } }),
  scope, text,
}));

// Reject empty chunks too: an endless run of immediate reads can starve a timer.
async function matchesBody(body: ReadableStream<Uint8Array>, expected: string) {
  const reader = body.getReader();
  let received = 0;
  let expired = false;
  const timeout = setTimeout(() => {
    expired = true;
    void reader.cancel().catch(() => {});
  }, 10_000);
  try {
    for (;;) {
      const { done, value } = await reader.read();
      if (expired) return false;
      if (done) return received === expected.length;
      if (!value.byteLength || received + value.byteLength > expected.length) return false;
      for (const byte of value) {
        if (byte !== expected.charCodeAt(received++)) return false;
      }
    }
  } catch {
    return false;
  } finally {
    clearTimeout(timeout);
    if (!expired) void reader.cancel().catch(() => {});
  }
}

function deny(status: number) {
  return new Response(null, { status });
}

export default {
  async fetch(request: Request, env: Env, ctx: { props?: { gateway?: string } }) {
    // Restrict binding creation at account level. Props distinguish configured bindings, not principals.
    if (ctx.props?.gateway !== "scope-ferry") return deny(403);
    if (request.url !== "https://backend.invalid/mcp") return deny(404);
    if (request.method !== "POST") return deny(405);
    const headers = request.headers;
    if (headers.get("content-type") !== "application/json" ||
        headers.get("accept") !== "application/json, text/event-stream" ||
        headers.get("mcp-protocol-version") !== "2025-11-25" ||
        headers.get("x-scope-ferry-contract") !== "fixture-v2" ||
        headers.has("content-encoding")) return deny(400);

    if (![env.TENANT_ID, env.INVITED_OID, env.BROKER_APP_ID, env.BACKEND_APP_ID]
          .every(id => typeof id === "string" && guid.test(id)) ||
        env.BACKEND_APP_ID === graph || env.BACKEND_APP_ID === env.BROKER_APP_ID) return deny(503);

    const token = /^Bearer ([\w-]+\.[\w-]+\.[\w-]+)$/.exec(headers.get("authorization") ?? "")?.[1];
    if (!token || token.length > 16384) return deny(401);

    const call = calls.find(c => headers.get("content-length") === String(c.body.length));
    if (!call || !request.body || !await matchesBody(request.body, call.body)) return deny(400);
    try {
      if (!await gatewayIdentity(headers.get("x-scope-ferry-identity"), env)) return deny(403);
    } catch {
      return deny(403);
    }
    try {
      if (!await authorized(token, env, call.scope)) return deny(403);
    } catch {
      return deny(401);
    }
    return Response.json({ jsonrpc: "2.0", id: 1, result: { content: [{ type: "text", text: call.text }] } },
      { headers: { "cache-control": "no-store" } });
  },
};
