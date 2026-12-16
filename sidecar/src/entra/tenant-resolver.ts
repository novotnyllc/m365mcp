import { setTimeout as delay } from "node:timers/promises";
import { tenantId, type Config } from "../config.ts";
import { type Identity, Unavailable } from "../store/types.ts";

export const authority = "https://login.microsoftonline.com/organizations";
export async function discovery(tenant: string, deadline = Infinity) {
  const url = "https://login.microsoftonline.com/" + tenant + "/v2.0/.well-known/openid-configuration";
  for (let i = 0; i < 3; i++) {
    const timeout = Math.min(5000, deadline - Date.now());
    if (timeout <= 0) throw new Unavailable();
    const result = await fetch(url, { redirect: "error", signal: AbortSignal.timeout(timeout) }).catch(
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
  // Share a startup budget across tenant lookups, leaving time for the
  // organizations document and listener discovery before ACA's 90s probe limit.
  const deadline = Date.now() + 30000;
  const pending = domains.values();
  async function resolveNext() {
    for (const domain of pending) {
      if (tenantId.safeParse(domain).success) resolved.set(domain, domain);
      else {
        const metadata = await discovery(domain, deadline);
        const tid = tenantId.parse(
          /^https:\/\/login\.microsoftonline\.com\/([^/]+)\/v2\.0$/.exec(metadata.issuer)?.[1],
        );
        resolved.set(domain, tid);
        console.log(JSON.stringify({ domain, tid }));
      }
    }
  }
  await Promise.all(Array.from({ length: Math.min(4, domains.size) }, resolveNext));
  const tenants = new Set(c.ALLOWED_TENANTS.map((t) => resolved.get(t)!));
  const pairs = new Set(subjects.map(([t, id]) => resolved.get(t!) + "/" + id));
  return ({ tid, oid }: Identity) => tenants.has(tid) || pairs.has(tid + "/" + oid);
}
