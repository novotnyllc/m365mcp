import { createRemoteJWKSet, type JWTVerifyGetKey } from "jose";
import type { Config } from "../config.ts";
import { Denied, now, Unavailable, type Identity } from "../store/types.ts";
import { challenge, random } from "../crypto/pkce.ts";
import { clientAuth } from "./client-auth.ts";
import { validate } from "./id-token.ts";
import { authority, discovery } from "./tenant-resolver.ts";

function actionScopes(scope: string | null) {
  return scope === null ? "openid profile" : scope + " openid profile";
}

// Entra can include earlier consent in a dynamic grant. Validate its response
// against the pinned catalog, never use the response to authorize operations.
function verifyActionScopes(c: Config, required: string, returned: unknown) {
  if (!c.M365_LISTENER_DIGEST || !c.PERMISSION_GROUPS || typeof returned !== "string" ||
      !/^[\x20-\x7e]+$/.test(returned)) throw new Denied();
  const configured = c.ENTRA_SCOPES ?? c.ALLOWED_SCOPES;
  const reviewed = new Set(c.PERMISSION_GROUPS.groups.flatMap(group => [
    ...(group.read?.scopes ?? []), ...(group.write?.scopes ?? []),
  ]).filter(name => configured.includes(name)).map(name => name.toLowerCase()));
  const graph = "https://graph.microsoft.com/";
  let present = false;
  for (const value of returned.trim().split(/ +/)) {
    if (["openid", "profile", "email", "offline_access"].includes(value.toLowerCase())) continue;
    const name = (value.startsWith(graph) ? value.slice(graph.length) : value).toLowerCase();
    if (!reviewed.has(name)) throw new Denied();
    if (name === required.toLowerCase()) present = true;
  }
  if (!present) throw new Denied();
}

function accessToken(data: Record<string, unknown>) {
  if (typeof data.access_token !== "string" || !data.access_token ||
      typeof data.expires_in !== "number" || !Number.isSafeInteger(data.expires_in) || data.expires_in <= 0)
    throw new Unavailable();
  return { access: data.access_token, expires: now() + data.expires_in };
}

function credentials(data: Record<string, unknown>, prior?: string) {
  const refresh = data.refresh_token === undefined ? prior : data.refresh_token;
  if (typeof refresh !== "string" || !refresh) throw new Unavailable();
  return { ...accessToken(data), refresh };
}

export class Interaction extends Error {
  claims?: string;
  constructor(claims?: string) {
    super();
    this.claims = claims;
  }
}

export class Entra {
  private config: Config;
  private jwks: JWTVerifyGetKey;
  private allowed: (user: Identity) => boolean;
  private requireIssuer: boolean;
  private auth: ReturnType<typeof clientAuth>;
  constructor(
    c: Config,
    jwks: JWTVerifyGetKey,
    allowed: (user: Identity) => boolean,
    requireIssuer: boolean,
    auth = clientAuth(c),
  ) {
    this.config = c;
    this.jwks = jwks;
    this.allowed = allowed;
    this.requireIssuer = requireIssuer;
    this.auth = auth;
  }
  static async connect(c: Config, allowed: (user: Identity) => boolean) {
    const keys = createRemoteJWKSet(new URL(authority + "/discovery/v2.0/keys"));
    const oidc = await discovery("organizations");
    return new Entra(c, keys, allowed, oidc.authorization_response_iss_parameter_supported === true);
  }
  authorize(scopes?: string[], claims?: string) {
    const verifier = random(),
      nonce = random();
    const url = new URL(authority + "/oauth2/v2.0/authorize");
    url.search = new URLSearchParams({
      client_id: this.config.ENTRA_CLIENT_ID,
      redirect_uri: this.config.PUBLIC_BASE_URL + "/callback",
      response_type: "code",
      response_mode: "query",
      nonce,
      code_challenge: challenge(verifier),
      code_challenge_method: "S256",
      scope: scopes
        ? [...scopes, "openid", "profile", "offline_access"].join(" ")
        : "openid profile email offline_access",
    }).toString();
    if (claims) url.searchParams.set("claims", claims);
    return { url, verifier, nonce };
  }
  // Action authentication cannot bootstrap a renewable delegation.
  authorizeAction(scope: string | null) {
    const auth = this.authorize();
    auth.url.searchParams.set("scope", actionScopes(scope));
    auth.url.searchParams.set("prompt", "login");
    auth.url.searchParams.set("max_age", "0");
    return auth;
  }
  private async request(
    params: Record<string, string>, consent: boolean, nonce?: string, action?: { started: number },
  ) {
    const body = new URLSearchParams({
      ...params,
      client_id: this.config.ENTRA_CLIENT_ID,
      ...(await this.auth()),
    });
    const response = await fetch(authority + "/oauth2/v2.0/token", {
      method: "POST",
      body,
      redirect: "error",
      signal: AbortSignal.timeout(15000),
    }).catch(() => {
      throw new Unavailable();
    });
    if (response.status >= 500 || response.status === 429) throw new Unavailable();
    const data = (await response.json().catch(() => null)) as Record<string, unknown> | null;
    if (!data || typeof data !== "object" || Array.isArray(data)) throw new Unavailable();
    if (!response.ok) {
      if (
        data.error === "interaction_required" ||
        data.error === "consent_required" ||
        (data.error === "invalid_grant" && data.suberror === "consent_required")
      ) {
        if (consent) throw new Interaction(typeof data.claims === "string" ? data.claims : undefined);
        throw new Denied();
      }
      if (data.error === "invalid_grant") throw new Denied();
      throw new Unavailable();
    }
    if (typeof data.id_token !== "string" || !data.id_token) throw new Unavailable();
    const identity = await validate(this.config, this.jwks, this.allowed, data.id_token, nonce, action);
    return { identity, data };
  }
  async exchange(code: string, verifier: string, nonce: string, iss: string | null) {
    const { identity, data } = await this.redeem(code, verifier, nonce, iss);
    return { ...identity, ...credentials(data) };
  }
  async exchangeAction(
    code: string, verifier: string, nonce: string, iss: string | null, scope: string | null, started: number,
  ) {
    const { identity, data } = await this.redeem(code, verifier, nonce, iss, { scope: actionScopes(scope), started });
    const { tid, oid, label } = identity;
    // A reconciliation verifies identity only. It cannot dispatch and never
    // receives access or refresh material from the exchange.
    if (scope === null) return { tid, oid, label };
    // Access tokens are opaque. Check Entra's authenticated scope response
    // and discard any unsolicited refresh material at the exchange boundary.
    verifyActionScopes(this.config, scope, data.scope);
    return { tid, oid, label, ...accessToken(data) };
  }
  private async redeem(
    code: string, verifier: string, nonce: string, iss: string | null, action?: { scope: string; started: number },
  ) {
    if (
      (!iss && this.requireIssuer) ||
      (iss !== null && !/^https:\/\/login\.microsoftonline\.com\/[0-9a-f-]{36}\/v2\.0$/.test(iss))
    )
      throw new Denied();
    const data = await this.request(
      {
        grant_type: "authorization_code",
        code,
        code_verifier: verifier,
        ...(action && { scope: action.scope }),
        redirect_uri: this.config.PUBLIC_BASE_URL + "/callback",
      },
      false,
      nonce,
      action,
    );
    if (iss !== null && data.identity.issuer !== iss) throw new Denied();
    return data;
  }
  async refresh(user: Identity, refresh: string, scopes: string[], consent = false) {
    const { identity, data } = await this.request(
      {
        grant_type: "refresh_token",
        refresh_token: refresh,
        scope: [...scopes, "openid", "profile", "offline_access"].join(" "),
      },
      consent,
    );
    if (identity.tid !== user.tid || identity.oid !== user.oid) throw new Denied();
    return credentials(data, refresh);
  }
}
