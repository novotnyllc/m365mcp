import { createRemoteJWKSet, jwtVerify } from "jose";

export interface GatewayPins {
  BACKEND_OIDC_ISSUER?: string;
  BACKEND_OIDC_SUBJECT?: string;
}

const guid = /^[a-f0-9]{8}-(?:[a-f0-9]{4}-){3}[a-f0-9]{12}$/;
const keySets = new Map<string, ReturnType<typeof createRemoteJWKSet>>();

export async function gatewayIdentity(token: string | null, env: GatewayPins) {
  const { BACKEND_OIDC_ISSUER: issuer, BACKEND_OIDC_SUBJECT: subject } = env;
  if (!token || token.length > 16384 ||
      typeof issuer !== "string" || !/^https:\/\/oidc\.cloudflare\.com\/accounts\/[a-f0-9]{32}$/.test(issuer) ||
      typeof subject !== "string" || !/^worker:[a-zA-Z0-9_-]{1,128}$/.test(subject)) return false;

  let keys = keySets.get(issuer);
  if (!keys) {
    keys = createRemoteJWKSet(new URL(`${issuer}/.well-known/jwks.json`));
    keySets.set(issuer, keys);
  }
  const audience = "urn:entra-mcp-example:fixture";
  const { payload, protectedHeader } = await jwtVerify(token, keys, {
    algorithms: ["RS256"], issuer, subject, audience, requiredClaims: ["iat", "nbf", "exp", "jti"],
  });
  const { iat, nbf, exp, jti } = payload;
  return typeof protectedHeader.kid === "string" && /^[!-~]+$/.test(protectedHeader.kid) &&
    payload.aud === audience && payload.execution === "deployed" &&
    typeof iat === "number" && Number.isSafeInteger(iat) && nbf === iat && exp === iat + 300 &&
    typeof jti === "string" && guid.test(jti);
}
