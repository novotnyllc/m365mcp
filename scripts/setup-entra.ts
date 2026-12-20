import { execFileSync } from "node:child_process";
import { createHash } from "node:crypto";
import { parseArgs } from "node:util";

const graph = "00000003-0000-0000-c000-000000000000";
const fixture = [
  { id: "061c7265-eab2-4e0b-901f-c524346818e3", value: "Fixture.Read", label: "Read the synthetic sample" },
  { id: "38528185-1ad9-4441-8a77-ac66e1165e34", value: "Fixture.Write", label: "Simulate a write to the synthetic sample" },
].map(({ id, value, label }) => ({
  id, value, type: "Admin", isEnabled: true, adminConsentDisplayName: label, adminConsentDescription: label,
}));

class SetupError extends Error {}
function check(ok: unknown, message: string): asserts ok {
  if (!ok) throw new SetupError(message);
}
function guid(value: unknown): string {
  check(typeof value === "string" && /^[a-f0-9]{8}-(?:[a-f0-9]{4}-){3}[a-f0-9]{12}$/.test(value), "Expected a lowercase GUID");
  return value;
}
function record(value: unknown): Record<string, unknown> {
  check(isRecord(value), "Missing Graph object");
  return value;
}
function isRecord(value: unknown): value is Record<string, unknown> {
  return value !== null && typeof value === "object" && !Array.isArray(value);
}
function rows(value: unknown) {
  check(Array.isArray(value), "Missing Graph collection");
  return value.map(record);
}

// Graph adds server-managed properties and can reorder collections.
function matches(actual: unknown, expected: unknown): boolean {
  if (Array.isArray(expected)) {
    if (!Array.isArray(actual) || actual.length !== expected.length) return false;
    const remaining = [...actual];
    return expected.every(item => {
      const index = remaining.findIndex(candidate => matches(candidate, item));
      if (index === -1) return false;
      remaining.splice(index, 1);
      return true;
    });
  }
  if (!expected || typeof expected !== "object") return actual === expected;
  return isRecord(actual) && Object.entries(expected).every(([key, value]) => matches(actual[key], value));
}

function azure(args: string[]): unknown {
  try {
    const out = execFileSync("az", args, { encoding: "utf8", timeout: 90_000, stdio: "pipe", maxBuffer: 8 * 1024 * 1024 });
    return out.trim() ? JSON.parse(out) : null;
  } catch {
    throw new SetupError("Azure CLI failed. Inspect identity, permissions and replication before retrying without --apply.");
  }
}

export async function setup(args: string[], run = azure) {
  const str = { type: "string" } as const;
  const { values: v, tokens } = parseArgs({ args, tokens: true, options: {
    subscription: str, tenant: str, operator: str, kind: str, name: str, origin: str, issuer: str, subject: str,
    "client-id": str, "backend-app-id": str, apply: str, "verify-consent": { type: "boolean" },
  } });
  check(tokens.length === Object.keys(v).length, "Duplicate or invalid options");
  const subscription = guid(v.subscription), tenant = guid(v.tenant), operator = guid(v.operator);
  const client = v["client-id"] === undefined ? undefined : guid(v["client-id"]);
  const backend = v["backend-app-id"] === undefined ? undefined : guid(v["backend-app-id"]);
  const { kind, name, origin, issuer, subject, apply } = v;
  const verify = v["verify-consent"];
  const api = kind === "backend";
  check(api || kind === "m365" || kind === "ferry", "Expected --kind backend, ferry or m365");
  check((kind === "ferry") === !!backend && backend !== graph && client !== graph && (!client || client !== backend),
    "Only ferry needs a separate --backend-app-id");
  if (verify) {
    check(!api && client && apply === undefined && name === undefined, "Consent verification requires a client and is read-only");
  } else {
    check(name && /^[a-zA-Z0-9][a-zA-Z0-9 ._-]{0,99}$/.test(name), "Expected a dedicated --name");
  }
  if (verify || api) {
    check(origin === undefined, "Unexpected --origin");
  } else {
    check(origin && URL.parse(origin)?.origin === origin && /^https:\/\/(?:[a-z0-9-]+\.)+[a-z]+$/.test(origin),
      "Expected a canonical HTTPS --origin");
  }
  if (!verify && !api && client) {
    check(issuer && /^https:\/\/oidc\.cloudflare\.com\/accounts\/[a-f0-9]{32}$/.test(issuer) &&
      subject && /^worker:[a-zA-Z0-9_-]{1,128}$/.test(subject), "Pin the deployed Worker --issuer and --subject");
  } else {
    check(issuer === undefined && subject === undefined, "Unexpected Worker identity");
  }

  const az = (...command: string[]) => run([...command, "--subscription", subscription, "--only-show-errors", "-o", "json"]);
  const rest = (path: string, method = "GET", body?: unknown) => az("rest", "--method", method,
    "--url", "https://graph.microsoft.com/v1.0/" + path, ...(body ? ["--body", JSON.stringify(body)] : []));
  function list(path: string) {
    const page = record(rest(path));
    check(!("@odata.nextLink" in page), "Incomplete directory result");
    return rows(page.value);
  }
  function find(collection: string, filter: string, fields: string) {
    const items = list(collection + "?$filter=" + encodeURIComponent(filter) + "&$select=" + fields);
    check(items.length <= 1, "Ambiguous directory result");
    return items[0];
  }
  check(matches(az("account", "show"), { id: subscription, tenantId: tenant, environmentName: "AzureCloud",
    state: "Enabled", user: { type: "user" } }) && record(rest("me?$select=id")).id === operator, "Wrong Azure account or tenant");

  const scopes = ["openid", "profile", "offline_access"];
  if (kind === "m365") scopes.push(...(await import("@m365mcp/graph/src/mail.ts")).delegatedScopes);
  const resources = api ? [] : [{ appId: graph, scopes }];
  if (backend) resources.push({ appId: backend, scopes: fixture.map(s => s.value) });
  const consent = new Map<string, string[]>();
  const requiredResourceAccess = resources.map(({ appId, scopes }) => {
    const sp = record(rest(`servicePrincipals(appId='${appId}')?$select=id,appId,accountEnabled,appOwnerOrganizationId,oauth2PermissionScopes`));
    check(sp.appId === appId && sp.accountEnabled === true, "Wrong or disabled resource");
    const exposed = rows(sp.oauth2PermissionScopes);
    if (appId === backend) check((verify || sp.appOwnerOrganizationId === tenant) && matches(exposed, fixture),
      "Unexpected backend owner or scope definitions");
    consent.set(guid(sp.id), scopes);
    const resourceAccess = scopes.map(scope => {
      const found = exposed.filter(s => s.value === scope && s.isEnabled === true);
      check(found.length === 1, "Missing or ambiguous delegated scope " + scope);
      return { id: guid(found[0]?.id), type: "Scope" };
    });
    return { resourceAppId: appId, resourceAccess };
  });

  function principal(appId: string) {
    const sp = find("servicePrincipals", `appId eq '${appId}'`,
      "id,appId,appOwnerOrganizationId,servicePrincipalType,accountEnabled,appRoles,keyCredentials,passwordCredentials");
    if (!sp) return;
    check(matches(sp, { appId, servicePrincipalType: "Application", accountEnabled: true,
      appRoles: [], keyCredentials: [], passwordCredentials: [] }) && (verify || sp.appOwnerOrganizationId === tenant),
      "Unexpected service principal");
    const path = "servicePrincipals/" + guid(sp.id);
    if (!verify) check(list(path + "/owners?$select=id").every(o => o.id === operator), "Unexpected service principal owner");
    check(!list(path + "/appRoleAssignments").length, "Application permissions are forbidden");
    const approved = new Set<string>();
    for (const grant of list(path + "/oauth2PermissionGrants")) {
      const resource = guid(grant.resourceId), allowed = consent.get(resource);
      check(grant.clientId === sp.id && allowed && typeof grant.scope === "string", "Unexpected delegated grant");
      const names = grant.scope.trim().split(/\s+/);
      check(names.every(s => allowed.includes(s)), "Unexpected delegated scope");
      if (grant.consentType === "Principal") {
        guid(grant.principalId);
      } else {
        check(grant.consentType === "AllPrincipals" && grant.principalId === null && !approved.has(resource),
          "Ambiguous tenant consent");
        if (verify) check(matches(names, allowed), "Incomplete tenant consent");
        approved.add(resource);
      }
    }
    if (verify) check(approved.size === resources.length, "Missing tenant consent");
    return sp;
  }

  const target = { tenant, subscription, operator, kind, name, client, origin, issuer, subject, resources };
  if (verify) {
    check(client && principal(client), "Missing client service principal");
    return { ...target, verifiedConsent: true };
  }

  const acct = [{ name: "acct", essential: false, source: null, additionalProperties: [] }];
  const registration = {
    displayName: name, tags: ["m365mcp-setup-" + kind], signInAudience: "AzureADMultipleOrgs",
    isFallbackPublicClient: false, servicePrincipalLockConfiguration: { isEnabled: true, allProperties: true },
    web: { redirectUris: api ? [] : [origin + "/oauth/callback"],
      implicitGrantSettings: { enableAccessTokenIssuance: false, enableIdTokenIssuance: false } },
    publicClient: { redirectUris: [] }, spa: { redirectUris: [] },
    optionalClaims: { idToken: api ? [] : acct, accessToken: api ? acct : [], saml2Token: [] },
    api: { acceptMappedClaims: false, requestedAccessTokenVersion: 2, oauth2PermissionScopes: api ? fixture : [],
      knownClientApplications: [], preAuthorizedApplications: [] },
    requiredResourceAccess,
  };
  type Change = { method: "POST" | "PATCH"; path: string; body: object };
  function inspect(id?: string): Change[] {
    const filter = id ? `appId eq '${id}'` : `displayName eq '${name}'`;
    const app = find("applications", filter, "id,appId,keyCredentials,passwordCredentials,appRoles,identifierUris," +
      Object.keys(registration).join(","));
    if (!id) {
      check(!app, "Name already in use. Verify ownership and pin --client-id");
      return [{ method: "POST", path: "applications", body: registration }];
    }
    check(app?.appId === id && matches(app, { keyCredentials: [], passwordCredentials: [], appRoles: [] }),
      "Missing app or unexpected credentials or roles");
    for (const [key, value] of Object.entries(registration)) check(matches(app[key], value), "Registration drift in " + key);
    const path = "applications/" + guid(app.id);
    check(list(path + "/owners?$select=id").every(o => o.id === operator), "Unexpected app owner");
    const changes: Change[] = [];
    const identifierUris = api ? ["api://" + id] : [];
    if (!matches(app.identifierUris, identifierUris)) {
      check(api && matches(app.identifierUris, []), "Unexpected resource identifier");
      changes.push({ method: "PATCH", path, body: { identifierUris } });
    }
    if (!principal(id)) changes.push({ method: "POST", path: "servicePrincipals", body: { appId: id } });
    const credentials = list(path + "/federatedIdentityCredentials");
    if (api || !issuer) check(!credentials.length, "Unexpected federated credential");
    else {
      const trust = { name: "cloudflare-worker", issuer, subject, audiences: ["api://AzureADTokenExchange"] };
      if (credentials.length) check(matches(credentials, [trust]), "Unexpected federated trust");
      else changes.push({ method: "POST", path: path + "/federatedIdentityCredentials", body: trust });
    }
    return changes;
  }

  const changes = inspect(client);
  const plan = { ...target, changes };
  const digest = createHash("sha256").update(JSON.stringify(plan)).digest("hex");
  if (apply === undefined) return changes.length ? { ...plan, digest } : plan;
  check(changes.length && apply === digest, "No changes or review digest mismatch");
  let id = client;
  for (const change of changes) {
    const result = rest(change.path, change.method, change.body);
    if (change.path === "applications") id = guid(record(result).appId);
  }
  const pending = inspect(id);
  check(!client || !pending.length, "Incomplete readback. Review again without --apply");
  return { ...target, client: id, registered: true, needsFinalization: !client, changes: pending };
}

if (import.meta.main) {
  try {
    console.log(JSON.stringify(await setup(process.argv.slice(2)), null, 2));
  } catch (error) {
    console.error(error instanceof SetupError ? error.message : "Invalid arguments or unexpected setup response");
    process.exitCode = 1;
  }
}
