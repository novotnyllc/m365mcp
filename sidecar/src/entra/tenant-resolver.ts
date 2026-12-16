import { setTimeout as delay } from "node:timers/promises";
import { tenantId, type Config } from "../config.ts";
import { type Identity, Unavailable } from "../store/types.ts";

export const authority = "https://login.microsoftonline.com/organizations";
export async function discovery(tenant: string) {
  const url = "https://login.microsoftonline.com/" + tenant + "/v2.0/.well-known/openid-configuration";
  for (let i = 0; i < 3; i++) {
    const result = await fetch(url, { redirect: "error", signal: AbortSignal.timeout(5000) }).catch(
      () => undefined,
    );
    if (result?.ok)
      return (await result.json()) as { issuer: string; authorization_response_iss_parameter_supported?: boolean };
    if (result && result.status < 500) break;
    if (i < 2) await delay(500);
  }
  throw new Unavailable();
}
export async function resolveTenants(c: Config) {
  const subjects = c.ALLOWED_SUBJECTS.map((s) => s.split("/"));
  const domains = new Set([...c.ALLOWED_TENANTS, ...subjects.map(([domain]) => domain!)]);
  const resolved = new Map<string, string>();
  for (const domain of domains) {
    if (tenantId.safeParse(domain).success) resolved.set(domain, domain);
    else {
      const metadata = await discovery(domain);
      const tid = tenantId.parse(
        /^https:\/\/login\.microsoftonline\.com\/([^/]+)\/v2\.0$/.exec(metadata.issuer)?.[1],
      );
      resolved.set(domain, tid);
      console.log(JSON.stringify({ domain, tid }));
    }
  }
  const tenants = new Set(c.ALLOWED_TENANTS.map((t) => resolved.get(t)!));
  const pairs = new Set(subjects.map(([t, id]) => resolved.get(t!) + "/" + id));
  return ({ tid, oid }: Identity) => tenants.has(tid) || pairs.has(tid + "/" + oid);
}
