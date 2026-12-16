import { jwtVerify, type JWTVerifyGetKey, errors } from "jose";
import { guid, tenantId, type Config } from "../config.ts";
import { Denied, type Identity, now, Unavailable } from "../store/types.ts";

export async function validate(
  c: Config,
  jwks: JWTVerifyGetKey,
  allowed: (user: Identity) => boolean,
  raw: string,
  nonce?: string,
  action?: { started: number },
) {
  const { payload } = await jwtVerify(raw, jwks, {
    algorithms: ["RS256"],
    audience: c.ENTRA_CLIENT_ID,
    requiredClaims: ["exp", "iss", "tid", "oid"],
  }).catch((error) => {
    if (
      error instanceof errors.JWKSTimeout ||
      error instanceof errors.JWKSNoMatchingKey ||
      error instanceof errors.JWKSInvalid ||
      error instanceof errors.JWKSMultipleMatchingKeys ||
      error instanceof errors.JWKInvalid ||
      !(error instanceof errors.JOSEError) ||
      error.code === "ERR_JOSE_GENERIC"
    )
      throw new Unavailable();
    throw new Denied();
  });
  if (action) {
    // Both clocks use whole Unix seconds. Allow the challenge's own second,
    // never an earlier authentication, a future timestamp or a stale challenge.
    const current = now();
    const authenticated = payload.auth_time;
    if (!Number.isSafeInteger(action.started) || action.started > current || current - action.started >= 300 ||
        typeof authenticated !== "number" || !Number.isSafeInteger(authenticated) ||
        authenticated < action.started || authenticated > current)
      throw new Denied();
  }
  const tid = tenantId.safeParse(payload.tid).data;
  const oid = guid.safeParse(payload.oid).data;
  if (
    !tid ||
    !oid ||
    payload.aud !== c.ENTRA_CLIENT_ID ||
    payload.iss !== "https://login.microsoftonline.com/" + tid + "/v2.0" ||
    (nonce !== undefined && payload.nonce !== nonce) ||
    (payload.acct !== 0 && !(c.ALLOW_GUESTS && (payload.acct === 1 || payload.acct === undefined))) ||
    (payload.idtyp !== undefined && payload.idtyp !== "user") ||
    !allowed({ tid, oid })
  )
    throw new Denied();
  const label = typeof payload.preferred_username === "string" ? payload.preferred_username : oid;
  return { tid, oid, label, issuer: payload.iss };
}
