import { base64url, createRemoteJWKSet, customFetch, decodeJwt, decodeProtectedHeader, jwtVerify } from "jose";
import { parseUniqueJSON } from "./body.ts";
import type { Reason, Signals } from "./signals.ts";

export type Identity = { tid: string; oid: string; name: string; email?: string; nickname?: string };
export type Credential = {
  accessToken: string;
  refreshToken: string;
  expiresAt: number;
  scopes: readonly string[];
  subject: string;
  nonceHash: string;
};
export type EntraConfig = {
  signals?: Signals;
  clientId: string;
  redirectUri: string;
  audience: string;
  assertion: Pick<OidcTokenBinding, "getToken">;
  assertionIssuer?: string;
  assertionSubject?: string;
  tenants: Readonly<Record<string, readonly string[]>>;
};
export type Leg = {
  state: string;
  nonce: string;
  challenge: string;
  scopes: readonly string[];
  identity?: Identity;
};

export class InteractionRequired extends Error {}

const login = "https://login.microsoftonline.com/";
const oidc = new Set(["openid", "profile", "offline_access", "email"]);
const guid = /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/;
// Microsoft personal accounts and first-party services are not customer organizations.
const reservedTenants = new Set(["9188040d-6c67-4c5b-b112-36a304b66dad", "f8cdef31-a31e-4b4a-93e4-5f571e91255a"]);
const bareScope = /^[a-zA-Z0-9][\w.-]*$/;
const keys = new Map<string, ReturnType<typeof createRemoteJWKSet>>();

function denied(): never {
  throw new Error("Entra authorization failed");
}

function check(condition: unknown): asserts condition {
  if (!condition) denied();
}

function record(value: unknown): value is Record<string, unknown> {
  return !!value && typeof value === "object" && !Array.isArray(value);
}

function token(value: unknown): value is string {
  return typeof value === "string" && /^[!-~]+$/.test(value);
}

async function hash(value: string) {
  const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(value));
  return base64url.encode(new Uint8Array(digest));
}

function tenant(config: EntraConfig, tid: unknown): asserts tid is string {
  check(typeof tid === "string" && guid.test(tid) && !reservedTenants.has(tid));
  check(Object.hasOwn(config.tenants, tid));
}

export function hasWorkerPins({ assertionIssuer, assertionSubject }: Pick<EntraConfig, "assertionIssuer" | "assertionSubject">) {
  return typeof assertionIssuer === "string" && /^https:\/\/oidc\.cloudflare\.com\/accounts\/[a-f0-9]{32}$/.test(assertionIssuer) &&
    typeof assertionSubject === "string" && /^worker:[a-zA-Z0-9_-]{1,128}$/.test(assertionSubject);
}

function parameters(config: EntraConfig, scopes: readonly string[], identity?: Identity) {
  check(hasWorkerPins(config));
  const callback = URL.parse(config.redirectUri);
  check(callback?.protocol === "https:" && config.redirectUri === callback.origin + "/oauth/callback");
  check(guid.test(config.clientId));
  const authority = login + (identity?.tid ?? "organizations") + "/oauth2/v2.0/";
  if (!identity) {
    check(scopes.length === 0);
    return { authority, scope: "openid profile" };
  }
  tenant(config, identity.tid);
  check(guid.test(identity.oid) && scopes.length > 0 && new Set(scopes).size === scopes.length);
  check(/^(?:api|https):\/\/[\w.-]+(?::\d+)?(?:\/[\w.-]+)*$/.test(config.audience));
  const allowed = config.tenants[identity.tid];
  const qualified = scopes.map(scope => {
    check(bareScope.test(scope) && !oidc.has(scope) && allowed?.includes(scope));
    return config.audience + "/" + scope;
  });
  return { authority, scope: [...qualified, "openid", "profile", "offline_access"].join(" ") };
}

function validateLeg(leg: Leg) {
  check(token(leg.state) && token(leg.nonce) && /^[\w-]{43}$/.test(leg.challenge));
}

export function authorizeUrl(config: EntraConfig, leg: Leg): string {
  validateLeg(leg);
  const { authority, scope } = parameters(config, leg.scopes, leg.identity);
  const url = new URL(authority + "authorize");
  url.search = new URLSearchParams({
    client_id: config.clientId,
    redirect_uri: config.redirectUri,
    response_type: "code",
    response_mode: "query",
    state: leg.state,
    nonce: leg.nonce,
    code_challenge: leg.challenge,
    code_challenge_method: "S256",
    scope,
  }).toString();
  if (!leg.identity) url.searchParams.set("prompt", "select_account");
  return url.href;
}

function signingKeys(tid: string) {
  let resolver = keys.get(tid);
  if (!resolver) {
    resolver = createRemoteJWKSet(new URL(login + tid + "/discovery/v2.0/keys"), {
      // Even a key selected by kid can be restricted to another issuer.
      [customFetch]: async (url, options) => {
        const response = await fetch(url, options);
        check(response.status === 200);
        const jwks: unknown = await response.json();
        check(record(jwks) && Array.isArray(jwks.keys));
        return Response.json({ keys: jwks.keys.filter((key: unknown) => record(key) && (
          key.issuer === undefined || key.issuer === login + tid + "/v2.0" ||
          key.issuer === login + "{tenantid}/v2.0"
        )) });
      },
    });
    keys.set(tid, resolver);
  }
  return resolver;
}

function label(value: unknown) {
  return typeof value === "string" && value.length <= 254 && !/[\p{Cc}\p{Cf}]/u.test(value) ? value.trim() : "";
}

async function verify(config: EntraConfig, raw: unknown, expected?: Identity) {
  check(token(raw));
  // Unverified tid only selects an already configured tenant's key set.
  const tid = decodeJwt(raw).tid;
  tenant(config, tid);
  check(!expected || expected.tid === tid);
  const { payload, protectedHeader } = await jwtVerify(raw, signingKeys(tid), {
    algorithms: ["RS256"],
    audience: config.clientId,
    issuer: login + tid + "/v2.0",
    requiredClaims: ["exp", "iat", "sub"],
  });
  const { oid, sub, iat } = payload;
  check(token(protectedHeader.kid) && payload.tid === tid && payload.aud === config.clientId);
  check(typeof iat === "number" && Number.isSafeInteger(iat) && iat <= Date.now() / 1000);
  check(token(sub) && typeof oid === "string" && guid.test(oid) && (!expected || expected.oid === oid));
  check(payload.idtyp === undefined || payload.idtyp === "user");
  check(payload.azp === undefined || payload.azp === config.clientId);
  const identity: Identity = { tid, oid, name: label(payload.name) };
  // Microsoft sends email only on request. The sign-in name is for display and never grants access.
  const email = label(payload.email) || label(payload.preferred_username);
  if (/^[^@\s]+@[^@\s]+$/.test(email)) identity.email = email;
  return { identity, subject: sub, nonce: payload.nonce, issuer: payload.iss, member: payload.acct === 0 || payload.acct === "0" };
}

async function request(config: EntraConfig, scopes: readonly string[], expected: Identity | undefined,
  grant: Record<string, string>, beforeFetch?: () => void) {
  let data: unknown;
  let status: number;
  let started: number;
  let failure: Reason | undefined = "upstream";
  try {
    const { authority, scope } = parameters(config, scopes, expected);
    const assertion = await config.assertion.getToken();
    failure = "worker_identity";
    // Entra verifies the native binding signature. RS256 needs at least 342 unpadded base64url characters.
    check(typeof assertion === "string" && assertion.length <= 16384 && /^[\w-]+\.[\w-]+\.[\w-]{342,}$/.test(assertion));
    const { alg, kid } = decodeProtectedHeader(assertion);
    const { aud, exp, iat, nbf, iss, sub, execution, jti } = decodeJwt(assertion);
    check(alg === "RS256" && token(kid) && aud === "api://AzureADTokenExchange");
    check(iss === config.assertionIssuer && sub === config.assertionSubject && execution === "deployed");
    check(typeof jti === "string" && guid.test(jti));
    started = Date.now();
    check(typeof iat === "number" && Number.isSafeInteger(iat) && nbf === iat && exp === iat + 300 &&
      nbf <= started / 1000 && exp > started / 1000);
    failure = undefined; // Live authority check counts its own stale denials.
    check(beforeFetch?.() === undefined);
    failure = "upstream";
    const response = await fetch(authority + "token", {
      method: "POST",
      redirect: "error",
      signal: AbortSignal.timeout(15000),
      body: new URLSearchParams({
        ...grant,
        scope,
        client_id: config.clientId,
        client_assertion: assertion,
        client_assertion_type: "urn:ietf:params:oauth:client-assertion-type:jwt-bearer",
      }),
    });
    status = response.status;
    data = parseUniqueJSON(await response.text());
    check(record(data));
  } catch (error) {
    if (failure) config.signals?.count(error instanceof DOMException && error.name === "TimeoutError" ? "timeout" : failure);
    denied();
  }
  if (status !== 200 || "error" in data) config.signals?.count("upstream");
  if (status === 400 && typeof data.error === "string" && [
    "invalid_grant", "interaction_required", "login_required", "account_selection_required", "consent_required",
  ].includes(data.error)) throw new InteractionRequired();
  check(status === 200 && !("error" in data));
  return { ...await verify(config, data.id_token, expected).catch(() => {
    config.signals?.count("identity");
    denied();
  }), data, started };
}

function credential(config: EntraConfig, scopes: readonly string[], result: Awaited<ReturnType<typeof request>>,
  nonceHash: string, prior?: Credential): Credential {
  const { data, identity, started, subject } = result;
  const { access_token, expires_in, token_type, scope } = data;
  const refreshToken = data.refresh_token === undefined ? prior?.refreshToken : data.refresh_token;
  if (typeof token_type !== "string" || token_type.toLowerCase() !== "bearer" ||
    !token(access_token) || !token(refreshToken) || typeof expires_in !== "number" || !Number.isSafeInteger(expires_in)) {
    config.signals?.count("upstream");
    denied();
  }
  const expiresAt = started + expires_in * 1000;
  if (!Number.isSafeInteger(expiresAt) || expiresAt <= Date.now()) {
    config.signals?.count("upstream");
    denied();
  }
  // A verified renewal that no longer proves authority must retire the existing grant.
  function requireScope(condition: unknown): asserts condition {
    if (!condition) config.signals?.count("scope");
    if (!condition && prior) throw new InteractionRequired();
    check(condition);
  }
  requireScope(typeof scope === "string");
  const granted = new Set<string>();
  const seen = new Set<string>();
  const prefix = config.audience + "/";
  for (const raw of scope.split(" ")) {
    const name = raw.startsWith(prefix) ? raw.slice(prefix.length) : raw;
    requireScope(bareScope.test(name) && !seen.has(name));
    seen.add(name);
    // Entra can add email by itself. It identifies the person and grants no access to data.
    if (oidc.has(name)) continue;
    requireScope(config.tenants[identity.tid]?.includes(name));
    granted.add(name);
  }
  // A token with other permissions belongs to no access level.
  requireScope(granted.size === scopes.length && scopes.every(scope => granted.has(scope)));
  return { accessToken: access_token, refreshToken, expiresAt, scopes: [...granted], subject, nonceHash };
}

export async function redeem(config: EntraConfig, leg: Leg, code: string, verifier: string,
  issuer: string | null = null): Promise<{ identity: Identity; credential?: Credential }> {
  validateLeg(leg);
  check(token(code) && /^[\w.~-]{43,128}$/.test(verifier) && await hash(verifier) === leg.challenge);
  if (issuer !== null) {
    const tid = issuer.split("/")[3];
    try {
      tenant(config, tid);
      check(issuer === login + tid + "/v2.0" && (!leg.identity || leg.identity.tid === tid));
    } catch {
      config.signals?.count("identity");
      denied();
    }
  }
  const result = await request(config, leg.scopes, leg.identity, {
    grant_type: "authorization_code",
    code,
    code_verifier: verifier,
    redirect_uri: config.redirectUri,
  });
  if (!result.member || result.nonce !== leg.nonce || (issuer !== null && issuer !== result.issuer)) {
    config.signals?.count("identity");
    denied();
  }
  const identity = result.identity;
  if (!leg.identity) return { identity };
  return { identity, credential: credential(config, leg.scopes, result, await hash(leg.nonce)) };
}

export async function renew(config: EntraConfig, identity: Identity, prior: Credential,
  scopes: readonly string[], beforeFetch?: () => void): Promise<Credential> {
  check(token(prior.refreshToken) && scopes.every(scope => prior.scopes.includes(scope)));
  const result = await request(config, scopes, identity, {
    grant_type: "refresh_token",
    refresh_token: prior.refreshToken,
  }, beforeFetch);
  if (result.subject !== prior.subject || (result.nonce !== undefined &&
    (!token(result.nonce) || await hash(result.nonce) !== prior.nonceHash))) {
    config.signals?.count("identity");
    denied();
  }
  if (!result.member) {
    config.signals?.count("identity");
    throw new InteractionRequired();
  }
  return credential(config, scopes, result, prior.nonceHash, prior);
}
