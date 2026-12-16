import { createRemoteJWKSet, type JWTVerifyGetKey } from "jose";
import type { Config } from "../config.ts";
import { Denied, now, Unavailable, type Identity } from "../store/types.ts";
import { challenge, random } from "../crypto/pkce.ts";
import { clientAuth } from "./client-auth.ts";
import { validate } from "./id-token.ts";
import { authority, discovery } from "./tenant-resolver.ts";

function accessToken(data: Record<string, unknown>) {
  if (typeof data.access_token !== "string" || !data.access_token ||
      typeof data.expires_in !== "number" || !Number.isSafeInteger(data.expires_in) || data.expires_in <= 0)
    throw new Unavailable();
  return { access: data.access_token, expires: now() + data.expires_in };
}

function credentials(c: Config, data: Record<string, unknown>, scopes: string[] = [], prior?: string) {
  // Entra may omit unchanged scopes or include previously consented Graph permissions.
  if (c.M365_LISTENER_DIGEST && data.scope !== undefined) {
    if (typeof data.scope !== "string" || !/^[!-~]+(?: [!-~]+)*$/.test(data.scope)) throw new Denied();
    const reviewed = new Set(c.PERMISSION_GROUPS!.groups.flatMap(group => [
      ...(group.read?.scopes ?? []), ...(group.write?.scopes ?? []),
    ]));
    const granted = new Set<string>();
    for (const raw of data.scope.split(" ")) {
      if (["openid", "profile", "email", "offline_access"].includes(raw)) continue;
      const name = raw.replace(/^https:\/\/graph\.microsoft\.com\//, "");
      if (!reviewed.has(name)) throw new Denied();
      granted.add(name);
    }
    if (!scopes.every(scope => granted.has(scope))) throw new Denied();
  }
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
  private async request(
    params: Record<string, string>, consent: boolean, nonce?: string,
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
    const identity = await validate(this.config, this.jwks, this.allowed, data.id_token, nonce);
    return { identity, data };
  }
  async exchange(code: string, verifier: string, nonce: string, iss: string | null, scopes?: string[]) {
    const { identity, data } = await this.redeem(code, verifier, nonce, iss);
    return { ...identity, ...credentials(this.config, data, scopes) };
  }
  private async redeem(
    code: string, verifier: string, nonce: string, iss: string | null,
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
        redirect_uri: this.config.PUBLIC_BASE_URL + "/callback",
      },
      false,
      nonce,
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
    return credentials(this.config, data, scopes, refresh);
  }
}
