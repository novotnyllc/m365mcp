import { execFileSync } from "node:child_process";
import { z } from "zod";
import { guid, tenantId } from "../sidecar/src/config.ts";

export const graphId = "00000003-0000-0000-c000-000000000000";
const graph = "https://graph.microsoft.com/v1.0";
export const authority = "https://login.microsoftonline.com/";
export const issuer = (tid: string) => authority + tid + "/v2.0";

export class SetupError extends Error {}
export function requireCondition(ok: unknown, message: string): asserts ok {
  if (!ok) throw new SetupError(message);
}

function az(...args: string[]): unknown {
  try {
    const out = execFileSync("az", [...args, "--only-show-errors", "-o", "json"], {
      encoding: "utf8", timeout: 90_000, maxBuffer: 8 * 1024 * 1024, stdio: "pipe",
    });
    return out.trim() ? JSON.parse(out) : null;
  } catch {
    // Never forward CLI arguments, stderr, tokens or response bodies.
    throw new SetupError("Azure CLI failed during " + args.slice(0, 2).join(" ") +
      ". Check account, permissions and directory replication, then retry.");
  }
}

const ids = z.object({ id: guid });
const none = z.array(z.unknown()).length(0);
const redirects = z.object({ redirectUris: z.array(z.string()) });
// Updates replace the optional-claim collections. Parse all supported
// token types and reject unfamiliar fields instead of silently dropping them.
const claims = z.array(z.strictObject({
  name: z.string(), essential: z.boolean(), source: z.string().nullable().optional(),
  additionalProperties: z.array(z.string()).nullish(),
}));
const application = ids.extend({
  appId: guid, tags: z.array(z.string()), signInAudience: z.string(),
  isFallbackPublicClient: z.boolean().nullable(),
  web: redirects.extend({ implicitGrantSettings: z.object({
    enableAccessTokenIssuance: z.boolean(), enableIdTokenIssuance: z.boolean(),
  }) }),
  publicClient: redirects, spa: redirects,
  servicePrincipalLockConfiguration: z.object({ isEnabled: z.boolean(), allProperties: z.boolean() }).nullable(),
  optionalClaims: z.strictObject({
    idToken: claims, accessToken: claims.nullish(), saml2Token: claims.nullish(), kerberosTicket: claims.nullish(),
  }).nullable(),
  keyCredentials: none, appRoles: none,
  passwordCredentials: z.array(z.object({ keyId: guid, endDateTime: z.string(), startDateTime: z.string() })).max(1),
  requiredResourceAccess: z.array(z.object({
    resourceAppId: z.literal(graphId),
    resourceAccess: z.array(z.object({ id: guid, type: z.literal("Scope") })),
  })).max(1),
});
export type Application = z.infer<typeof application>;
const spSchema = ids.extend({
  appId: guid, appOwnerOrganizationId: tenantId, servicePrincipalType: z.literal("Application"),
  accountEnabled: z.literal(true), appRoles: none, keyCredentials: none, passwordCredentials: none,
});
const fic = z.object({
  name: z.string(), issuer: z.string(), subject: z.string(), audiences: z.array(z.string()).length(1),
});
const grant = z.object({
  id: z.string().regex(/^[A-Za-z0-9_-]+$/), resourceId: guid,
  clientId: guid, consentType: z.enum(["AllPrincipals", "Principal"]), scope: z.string(),
});

export function directory(tid: string, desired: string[]) {
  const account = z.object({ id: guid, tenantId: tenantId, environmentName: z.literal("AzureCloud") })
    .parse(az("account", "show"));
  requireCondition(account.tenantId === tid, "Active Azure CLI tenant does not match --tenant-id");

  function rest(path: string, method = "GET", data?: unknown) {
    try {
      return az("rest", "--method", method, "--url", graph + path, "--subscription", account.id,
        ...(data === undefined ? [] : ["--body", JSON.stringify(data)]));
    } catch {
      throw new SetupError("Graph " + method + " " + path.split("?")[0] +
        " failed. Check operator permissions and replication, then retry.");
    }
  }
  // Each of these queries should return zero or one result. Never ignore a second page.
  function one<T>(path: string, schema: z.ZodType<T>) {
    const result = z.object({ value: z.array(schema).max(1), "@odata.nextLink": z.never().optional() })
      .safeParse(rest(path));
    if (!result.success) {
      const field = result.error.issues[0]?.path.join(".");
      throw new SetupError("Ambiguous or unsafe directory result at " + path.split("?")[0] + " (" + field + ")");
    }
    return result.data.value[0];
  }

  const resource = z.object({
    id: guid, appId: z.literal(graphId), oauth2PermissionScopes: z.array(z.object({
      id: guid, value: z.string(), isEnabled: z.boolean(),
    })),
  }).parse(rest("/servicePrincipals(appId='" + graphId + "')?$select=id,appId,oauth2PermissionScopes"));
  const enabled = resource.oauth2PermissionScopes.filter(s => s.isEnabled);
  const scopes = new Map(enabled.map(s => [s.value, s.id]));
  const names = new Map(enabled.map(s => [s.id, s.value]));
  const operator = ids.parse(rest("/me?$select=id")).id;

  function checkOwner(path: string) {
    const owner = one(path + "/owners?$select=id", ids);
    requireCondition(!owner || owner.id === operator, "Unexpected owner at " + path);
  }

  function findApp(filter: string) {
    const app = one("/applications?$filter=" + encodeURIComponent(filter) +
      "&$select=" + Object.keys(application.shape).join(","), application);
    if (!app) return;
    const path = "/applications/" + app.id;
    checkOwner(path);
    const credential = one(path + "/federatedIdentityCredentials", fic);
    requireCondition(!credential || !app.passwordCredentials.length, "Unexpected second credential");
    const required = (app.requiredResourceAccess[0]?.resourceAccess ?? []).map(p => {
      const value = names.get(p.id);
      requireCondition(value, "Unknown or disabled Graph delegated scope in registration");
      return value;
    });
    return { app, path, credential, required };
  }

  function findPrincipal(clientId: string) {
    const sp = one("/servicePrincipals?$filter=appId%20eq%20'" + clientId +
      "'&$select=" + Object.keys(spSchema.shape).join(","), spSchema);
    if (!sp) return;
    requireCondition(sp.appId === clientId && sp.appOwnerOrganizationId === tid, "Wrong service principal");
    const path = "/servicePrincipals/" + sp.id;
    checkOwner(path);
    requireCondition(!one(path + "/appRoleAssignments", ids), "Application permissions are forbidden");
    requireCondition(!one(path + "/transitiveMemberOf", ids), "Unexpected directory role or group membership");
    const direct = "/roleManagement/directory/roleAssignments?$filter=principalId%20eq%20'" + sp.id + "'";
    requireCondition(!one(direct, z.object({ id: z.string() })), "Unexpected directory role assignment");
    const subscriptions = z.array(z.object({ id: guid, tenantId: guid })).parse(az("account", "list"));
    const home = subscriptions.filter(s => s.tenantId === tid);
    requireCondition(home.some(s => s.id === account.id), "Cannot inventory home subscription");
    for (const sub of home) {
      for (const flag of ["--all", "--include-inherited"]) {
        const roles = az("role", "assignment", "list", "--subscription", sub.id,
          "--assignee-object-id", sp.id, flag, "--fill-principal-name", "false", "--fill-role-definition-name", "false");
        requireCondition(none.safeParse(roles).success, "Unexpected Azure role or incomplete role inventory");
      }
    }
    // Per-user sign-in grants can coexist with tenant-wide Graph consent.
    // Refuse unexpected privileges, resources or unread pages before any update.
    const grants = z.object({ value: z.array(grant), "@odata.nextLink": z.never().optional() })
      .parse(rest(path + "/oauth2PermissionGrants")).value;
    const allowed = new Set([...desired, "openid", "profile", "email", "offline_access"]);
    for (const g of grants) {
      requireCondition(g.clientId === sp.id && g.resourceId === resource.id, "Unexpected delegated resource");
      if (g.consentType === "Principal") {
        requireCondition(g.scope.split(" ").every(s => allowed.has(s)), "Unexpected per-user delegated grant");
      }
    }
    const admin = grants.filter(g => g.consentType === "AllPrincipals");
    requireCondition(admin.length <= 1, "Ambiguous admin consent");
    return { id: sp.id, consent: admin[0] };
  }
  function checkUami(oid: string) {
    const identities = z.array(z.object({ principalId: guid, tenantId: guid })).parse(
      az("identity", "list", "--subscription", account.id));
    requireCondition(identities.some(i => i.principalId === oid && i.tenantId === tid),
      "Expected a home-tenant UAMI in the active subscription");
  }
  return { findApp, findPrincipal, checkUami, rest, scopes, resourceId: resource.id };
}

// Only definite failures before a write can release the reserved secret files.
export class RequestRejected extends SetupError {}

async function request(url: string, init?: RequestInit): Promise<unknown> {
  const response = await fetch(url, { ...init, redirect: "error", signal: AbortSignal.timeout(20_000) });
  if (!response.ok) {
    const message = "Microsoft identity request failed (HTTP " + response.status + ")";
    if ([400, 401, 403, 404].includes(response.status)) throw new RequestRejected(message);
    throw new SetupError(message);
  }
  return response.json();
}

// Explicit tenant tokens avoid changing the active subscription to resolve external UPNs.
// Use HTTPS directly for password issuance to keep the response out of CLI logs.
async function graphRequest(tid: string, path: string, data?: unknown) {
  let accessToken: string;
  try {
    accessToken = z.object({ tenant: z.literal(tid), accessToken: z.string().min(1) })
      .parse(az("account", "get-access-token", "--tenant", tid, "--resource-type", "ms-graph")).accessToken;
  } catch {
    throw new RequestRejected("Failed to obtain a Graph access token for the requested tenant");
  }
  return request(graph + path, {
    method: data ? "POST" : "GET", body: JSON.stringify(data),
    headers: { Authorization: "Bearer " + accessToken, "Content-Type": "application/json" },
  });
}
export async function addPassword(tid: string, path: string) {
  const endDateTime = new Date(Date.now() + 180 * 24 * 60 * 60 * 1000).toISOString();
  return z.object({ keyId: guid, secretText: z.string().min(1) }).parse(await graphRequest(tid, path + "/addPassword", {
    passwordCredential: { displayName: "m365mcp off-Azure", endDateTime },
  }));
}

export async function resolvePolicy(tenants: string[], subjects: string[], upns: string[]) {
  const domains = new Map<string, string>();
  for (const domain of new Set([...tenants, ...subjects])) {
    requireCondition(domain.length <= 253 &&
      /^(?:[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.)+[a-z][a-z0-9-]{0,61}[a-z0-9]$/.test(domain),
    "Invalid tenant domain");
    const metadata = await request(issuer(domain) + "/.well-known/openid-configuration");
    const { issuer: resolved } = z.object({ issuer: z.string() }).parse(metadata);
    const tid = tenantId.parse(resolved.split("/")[3]);
    requireCondition(resolved === issuer(tid), "Untrusted OIDC issuer");
    domains.set(domain, tid);
    console.log(domain + " -> " + tid);
  }
  const pins: string[] = [];
  for (const upn of upns) {
    const [name, domain, extra] = upn.split("@");
    const tid = domain && domains.get(domain);
    requireCondition(name && extra === undefined && tid, "UPN requires an explicitly approved domain");
    const user = await graphRequest(tid, "/users/" + encodeURIComponent(upn) + "?$select=id,userPrincipalName,userType");
    const { id, userPrincipalName } = ids.extend({
      userPrincipalName: z.string(), userType: z.literal("Member"),
    }).parse(user);
    requireCondition(userPrincipalName.toLowerCase() === upn, "UPN mismatch");
    pins.push(tid + "/" + id);
    console.log(domain + "/" + id + " -> " + tid + "/" + id);
  }
  if (tenants.length) console.log("ALLOWED_TENANTS=" + tenants.join(","));
  if (pins.length) console.log("ALLOWED_SUBJECTS=" + pins.join(","));
}
