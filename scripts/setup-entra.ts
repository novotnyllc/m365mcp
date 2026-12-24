import { execFileSync } from "node:child_process";
import { createHash, randomBytes } from "node:crypto";
import { parseArgs } from "node:util";
import { levelScopes, type LevelName } from "@m365mcp/graph/src/scopes.ts";

const graph = "00000003-0000-0000-c000-000000000000";
const identity = ["openid", "profile", "offline_access"];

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

const scopeName = /^[a-zA-Z0-9][a-zA-Z0-9._-]*$/;

function grantScopes(scope: unknown) {
  // Directory grants may include U+0020 padding. Keep the single space between tokens strict.
  check(typeof scope === "string" && scope.length <= 3850, "Unexpected delegated scope");
  const names = scope.replace(/^ +| +$/g, "").split(" ");
  check(names.every(name => scopeName.test(name)) && new Set(names).size === names.length, "Unexpected delegated scope");
  return names;
}

function fingerprint(value: unknown) {
  return createHash("sha256").update(JSON.stringify(value)).digest("hex");
}

type Send = (url: string, init: RequestInit) => Promise<Response>;
type Operator = { run: typeof azure; send: Send; interactive?: boolean; ci?: boolean };
export async function setup(args: string[], { run, send, interactive, ci }: Operator = {
  run: azure, send: fetch, interactive: process.stdin.isTTY && process.stdout.isTTY,
  ci: "CI" in process.env || "GITHUB_ACTIONS" in process.env,
}) {
  const str = { type: "string" } as const;
  const { values: v, tokens } = parseArgs({ args, tokens: true, options: {
    subscription: str, tenant: str, operator: str, name: str, origin: str, issuer: str, subject: str, level: str,
    "client-id": str, consent: str, apply: str, "verify-consent": { type: "boolean" },
    "verify-registration": { type: "boolean" }, "prepare-admin-consent": { type: "boolean" },
    "show-tenant-label": { type: "boolean" },
  } });
  check(tokens.length === Object.keys(v).length, "Duplicate or invalid options");
  const subscription = guid(v.subscription), tenant = guid(v.tenant), operator = guid(v.operator);
  const client = v["client-id"] === undefined ? undefined : guid(v["client-id"]);
  const { name, origin, issuer, subject, apply, level } = v;
  check(level && Object.hasOwn(levelScopes, level), "Expected --level read-only, standard or elevated");
  const verify = v["verify-consent"];
  const showLabel = v["show-tenant-label"];
  check(!showLabel || (verify && interactive && !ci), "Show a tenant label only with --verify-consent in a private terminal");
  const prepare = v["prepare-admin-consent"];
  const verifyRegistration = v["verify-registration"];
  if (prepare || verifyRegistration) {
    check(client && !verify && !(prepare && verifyRegistration) && apply === undefined && v.consent === undefined,
      "Use one read-only registration or admin check with a pinned Web client");
  }
  check(verify ? v.consent === "tenant" : v.consent === undefined, "Use --consent tenant only with --verify-consent");
  check(client !== graph, "The client must be separate from Microsoft Graph");
  if (verify) {
    check(client && apply === undefined && name === undefined, "Consent verification requires a client and is read-only");
  } else {
    check(name && /^[a-zA-Z0-9][a-zA-Z0-9 ._()-]{0,99}$/.test(name), "Expected a dedicated --name");
  }
  check(origin && URL.parse(origin)?.origin === origin && /^https:\/\/(?:[a-z0-9-]+\.)+[a-z]+$/.test(origin),
    "Expected a canonical HTTPS --origin");
  if (!verify && client) {
    check(issuer && /^https:\/\/oidc\.cloudflare\.com\/accounts\/[a-f0-9]{32}$/.test(issuer) &&
      subject && /^worker:[a-zA-Z0-9_-]{1,128}$/.test(subject), "Pin the deployed Worker --issuer and --subject");
  } else {
    check(issuer === undefined && subject === undefined, "Unexpected Worker identity");
  }

  const scopes = [...identity, ...levelScopes[level as LevelName]];
  check(scopes.every(scope => scopeName.test(scope)) && new Set(scopes).size === scopes.length &&
    scopes.length <= 400 && scopes.join(" ").length <= 3850, "Invalid delegated scopes");

  const az = (...command: string[]) => run([...command, "--subscription", subscription, "--only-show-errors", "-o", "json"]);
  check(matches(az("account", "show"), { id: subscription, tenantId: tenant, environmentName: "AzureCloud",
    state: "Enabled", user: { type: "user" } }), "Wrong Azure account or tenant");
  // az rest can select the default Graph account despite --subscription.
  const auth = record(az("account", "get-access-token", "--resource-type", "ms-graph"));
  const token = auth.accessToken;
  check(auth.subscription === subscription && auth.tenant === tenant && auth.tokenType === "Bearer" &&
    typeof token === "string" && /^\S+$/.test(token), "Wrong Azure token context");
  async function rest(path: string, method = "GET", body?: unknown): Promise<unknown> {
    try {
      const response = await send("https://graph.microsoft.com/v1.0/" + path, {
        method, redirect: "error", signal: AbortSignal.timeout(30_000),
        headers: { Authorization: "Bearer " + token, "Content-Type": "application/json" },
        body: JSON.stringify(body),
      });
      if (response.ok) return response.status === 204 ? null : await response.json();
    } catch {
      // Do not propagate request headers, CLI errors or directory responses.
    }
    throw new SetupError("Graph " + method + " failed. Inspect the directory before retrying without --apply.");
  }
  const me = record(await rest("me?$select=id,userType"));
  check(me.id === operator, "Wrong Azure operator");
  check(me.userType === "Member", "A verified member is required");
  async function list(path: string) {
    const page = record(await rest(path));
    check(!("error" in page) && !("@odata.nextLink" in page), "Incomplete directory result");
    return rows(page.value);
  }
  async function find(collection: string, filter: string, fields: string) {
    const items = await list(collection + "?$filter=" + encodeURIComponent(filter) + "&$select=" + fields);
    check(items.length <= 1, "Ambiguous directory result");
    return items[0];
  }

  let tenantLabel: string | undefined;
  if (!verify || showLabel) {
    const organizations = await list("organization?$select=id,displayName");
    const org = organizations[0];
    check(organizations.length === 1 && org?.id === tenant, "Wrong or ambiguous tenant directory");
    const label = org.displayName;
    check(typeof label === "string" && label.length <= 128 && label.trim() === label &&
      /[\p{L}\p{N}]/u.test(label) && !/[\p{Cc}\p{Cf}\p{Cs}\p{Zl}\p{Zp}]/u.test(label) &&
      !/[a-f0-9]{8}(?:-?[a-f0-9]{4}){3}-?[a-f0-9]{12}/i.test(label), "Missing or unsafe tenant display name");
    tenantLabel = label;
  }

  const resources = [{ appId: graph, scopes }];
  const graphPermissions = new Map<string, string>();
  const resource = record(await rest(`servicePrincipals(appId='${graph}')?$select=id,appId,accountEnabled,oauth2PermissionScopes`));
  check(resource.appId === graph && resource.accountEnabled === true, "Wrong or disabled resource");
  const graphPrincipal = guid(resource.id);
  const exposed = rows(resource.oauth2PermissionScopes);
  const resourceAccess = scopes.map(scope => {
    const found = exposed.filter(s => s.value === scope && s.isEnabled === true);
    check(found.length === 1, "Missing or ambiguous delegated scope " + scope);
    const id = guid(found[0]?.id);
    graphPermissions.set(scope, id);
    return { id, type: "Scope" };
  });
  check(new Set(resourceAccess.map(r => r.id)).size === scopes.length, "Ambiguous delegated permission IDs");
  const requiredResourceAccess = [{ resourceAppId: graph, resourceAccess }];

  const redirectUris = [origin + "/oauth/callback"];
  async function principal(appId: string) {
    const sp = await find("servicePrincipals", `appId eq '${appId}'`,
      "id,appId,displayName,appOwnerOrganizationId,servicePrincipalType,accountEnabled,appRoles,keyCredentials,passwordCredentials,replyUrls");
    if (!sp) return;
    check(matches(sp, { appId, servicePrincipalType: "Application", accountEnabled: true,
      appRoles: [], keyCredentials: [], passwordCredentials: [] }) && (verify || sp.appOwnerOrganizationId === tenant),
      "Unexpected service principal");
    check(matches(sp.replyUrls, redirectUris), "Unexpected service principal reply URLs");
    check(sp.id !== graphPrincipal && (verify || sp.displayName === name),
      "Unexpected service principal identity");
    const path = "servicePrincipals/" + guid(sp.id);
    if (!verify) check((await list(path + "/owners?$select=id")).every(o => o.id === operator), "Unexpected service principal owner");
    check(!(await list(path + "/appRoleAssignments")).length, "Application permissions are forbidden");
    let approved = false;
    const grants: string[] = [];
    const users = new Set<string>();
    const delegated = (await list(path + "/oauth2PermissionGrants")).map(grant => ({ grant, names: grantScopes(grant.scope) }));
    const manifestHash = (names: string[]) => fingerprint({
      tenant, appId, origin, principal: sp.id, owner: guid(sp.appOwnerOrganizationId),
      resource: graph, resourcePrincipal: graphPrincipal,
      scopes: names.toSorted().map(scope => [scope, graphPermissions.get(scope)]),
    });
    for (const { grant, names } of delegated) {
      const resource = guid(grant.resourceId);
      check(grant.clientId === sp.id && resource === graphPrincipal, "Unexpected delegated grant");
      check(typeof grant.id === "string" && /^[!-~]+$/.test(grant.id), "Missing delegated grant ID");
      check(names.every(s => scopes.includes(s)), "Unexpected delegated scope");
      if (grant.consentType === "Principal") {
        const key = resource + "/" + guid(grant.principalId);
        check(!users.has(key), "Duplicate individual consent");
        users.add(key);
      } else {
        check(grant.consentType === "AllPrincipals" && grant.principalId === null, "Unexpected consent principal");
        check(!approved, "Duplicate delegated grant");
        if (prepare || verify) check(matches(names, scopes), "Incomplete tenant consent");
        approved = true;
      }
      grants.push(fingerprint([grant.id, resource, grant.consentType, grant.principalId, names.sort()]));
    }
    if (verify) check(approved, "Missing tenant consent");
    return { grantCount: grants.length, consentFingerprint: fingerprint(grants.sort()),
      manifestFingerprint: manifestHash(scopes),
      ...((verify || verifyRegistration || prepare) && { servicePrincipalId: sp.id, homeTenant: guid(sp.appOwnerOrganizationId) }),
      ...(prepare && {
        verifiedConsent: approved,
        adminConsent: approved ? "already-approved" : "approval-required",
      }) };
  }

  const target = { tenant, subscription, operator, name, level, client, origin, issuer, subject, resources,
    consentMode: prepare ? "tenant" : v.consent, scopeFingerprint: fingerprint(scopes.toSorted()) };
  if (verify) {
    const current = client && await principal(client);
    check(current, "Missing client service principal");
    // A customer tenant can inspect its grants without access to the home application.
    return { ...target, ...current, verification: "delegated-grants-only", verifiedConsent: true,
      homeRegistrationVerified: false, ...(showLabel && { tenantLabel }) };
  }

  const acct = [{ name: "acct", essential: false, source: null, additionalProperties: [] }];
  const registration = {
    displayName: name, tags: ["m365mcp-setup-m365"], signInAudience: "AzureADMultipleOrgs",
    isFallbackPublicClient: false, servicePrincipalLockConfiguration: { isEnabled: true, allProperties: true },
    web: { redirectUris,
      implicitGrantSettings: { enableAccessTokenIssuance: false, enableIdTokenIssuance: false } },
    publicClient: { redirectUris: [] }, spa: { redirectUris: [] },
    optionalClaims: { idToken: acct, accessToken: [], saml2Token: [] },
    api: { acceptMappedClaims: false, requestedAccessTokenVersion: 2, oauth2PermissionScopes: [],
      knownClientApplications: [], preAuthorizedApplications: [] },
    requiredResourceAccess,
  };
  type Change = { method: "POST"; path: string; body: object };
  const empty: Partial<Awaited<ReturnType<typeof principal>>> = { grantCount: 0, consentFingerprint: fingerprint([]) };
  async function inspect(id?: string) {
    const filter = id ? `appId eq '${id}'` : `displayName eq '${name}'`;
    const app = await find("applications", filter, "id,appId,keyCredentials,passwordCredentials,appRoles,identifierUris," +
      Object.keys(registration).join(","));
    const changes: Change[] = [];
    if (!id) {
      check(!app, "Name already in use. Verify ownership and pin --client-id");
      changes.push({ method: "POST", path: "applications", body: registration });
      return { ...empty, changes };
    }
    check(app?.appId === id && matches(app, { keyCredentials: [], passwordCredentials: [], appRoles: [] }),
      "Missing app or unexpected credentials or roles");
    const path = "applications/" + guid(app.id);
    for (const [key, value] of Object.entries(registration)) {
      check(matches(app[key], value), "Registration drift in " + key);
    }
    check((await list(path + "/owners?$select=id")).every(o => o.id === operator), "Unexpected app owner");
    check(matches(app.identifierUris, []), "Unexpected resource identifier");
    const current = await principal(id);
    if (!current) changes.push({ method: "POST", path: "servicePrincipals", body: { appId: id } });
    const credentials = await list(path + "/federatedIdentityCredentials");
    if (!issuer) check(!credentials.length, "Unexpected federated credential");
    else {
      const trust = { name: "cloudflare-worker", issuer, subject, audiences: ["api://AzureADTokenExchange"] };
      if (credentials.length) check(matches(credentials, [trust]), "Unexpected federated trust");
      else changes.push({ method: "POST", path: path + "/federatedIdentityCredentials", body: trust });
    }
    return { ...(current ?? empty), changes };
  }

  const plan = { ...target, ...await inspect(client) };
  const { changes, consentFingerprint } = plan;
  const unchanged = (next: Awaited<ReturnType<typeof inspect>>) => next.consentFingerprint === consentFingerprint &&
    (!plan.manifestFingerprint || next.manifestFingerprint === plan.manifestFingerprint);
  if (verifyRegistration || prepare) {
    check(!changes.length && plan.servicePrincipalId, "Finalize and verify the registration and Worker trust first");
    const home = { ...plan, homeRegistrationVerified: true };
    if (verifyRegistration) return { ...home, verification: "home-registration-only" };
    if (!interactive || ci || plan.adminConsent === "already-approved") return home;
    check(client && redirectUris[0], "Missing consent target");
    const url = new URL("https://login.microsoftonline.com/" + tenant + "/v2.0/adminconsent");
    url.search = new URLSearchParams({
      client_id: client, redirect_uri: redirectUris[0], scope: "https://graph.microsoft.com/.default",
      state: "admin." + randomBytes(32).toString("base64url"),
    }).toString();
    return { ...home, adminConsentUrl: url.href };
  }
  const digest = fingerprint(plan);
  if (apply === undefined) return changes.length ? { ...plan, digest } : plan;
  check(changes.length && apply === digest, "No changes or review digest mismatch");
  let id = client;
  for (const [index, change] of changes.entries()) {
    if (client && change.path.endsWith("/federatedIdentityCredentials")) {
      const latest = await inspect(client);
      check(unchanged(latest) && matches(latest.changes, changes.slice(index)),
        "Registration or consent changed before write. Review again without --apply");
    }
    const result = await rest(change.path, change.method, change.body);
    if (change.path === "applications") id = guid(record(result).appId);
  }
  const pending = await inspect(id);
  check(unchanged(pending) && (!client || !pending.changes.length), "Incomplete readback. Review again without --apply");
  return { ...target, client: id, registered: true, needsFinalization: !client, ...pending };
}

if (import.meta.main) {
  try {
    console.log(JSON.stringify(await setup(process.argv.slice(2)), null, 2));
  } catch (error) {
    console.error(error instanceof SetupError ? error.message : "Invalid arguments or unexpected setup response");
    process.exitCode = 1;
  }
}
