import { execFileSync } from "node:child_process";
import { createHash, randomBytes } from "node:crypto";
import { parseArgs } from "node:util";

const graph = "00000003-0000-0000-c000-000000000000";
// Frozen registration baselines. The upgrade target always comes from the active catalog.
const identity = ["openid", "profile", "offline_access"];
const mailRead = [...identity, "User.Read", "Mail.Read"];
const mail = [...mailRead, "Mail.ReadWrite", "Mail.Send"];
const stageNames = {
  m365: ["M365 MCP Cloudflare Stage", "Productivity Connector"],
  ferry: ["Scope Ferry Cloudflare Stage", "Sample Workspace"],
  backend: ["Scope Ferry Fixture Stage", "Sample Workspace API"],
} as const;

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

export function reviewedAdditions(previous: readonly string[], scopes: readonly string[]) {
  check(previous.every(scope => scopes.includes(scope)), "The catalog would remove an existing permission");
  check(new Set(scopes).size === scopes.length && scopes.length <= 400 && scopes.join(" ").length <= 3850,
    "Duplicate scopes or delegated manifest exceeds Microsoft limits");
  return scopes.filter(scope => !previous.includes(scope));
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
    subscription: str, tenant: str, operator: str, kind: str, name: str, origin: str, issuer: str, subject: str,
    "client-id": str, "backend-app-id": str, "upgrade-from": str, consent: str, apply: str, "verify-consent": { type: "boolean" },
    "rename-stage": { type: "boolean" }, "application-object-id": str, "principal-object-id": str,
    "prepare-admin-consent": { type: "boolean" }, manifest: str, "show-tenant-label": { type: "boolean" },
  } });
  check(tokens.length === Object.keys(v).length, "Duplicate or invalid options");
  const subscription = guid(v.subscription), tenant = guid(v.tenant), operator = guid(v.operator);
  const client = v["client-id"] === undefined ? undefined : guid(v["client-id"]);
  const backend = v["backend-app-id"] === undefined ? undefined : guid(v["backend-app-id"]);
  const { kind, name, origin, issuer, subject, apply } = v;
  const verify = v["verify-consent"];
  const showLabel = v["show-tenant-label"];
  check(!showLabel || (verify && interactive && !ci), "Show a tenant label only with --verify-consent in a private terminal");
  const prepare = v["prepare-admin-consent"];
  const manifest = v.manifest;
  const api = kind === "backend";
  check(api || kind === "m365" || kind === "ferry", "Expected --kind backend, ferry or m365");
  const upgrade = v["upgrade-from"];
  check(upgrade === undefined || ((upgrade === "mail-read" || upgrade === "mail") && kind === "m365" && client && !verify),
    "Use --upgrade-from mail-read or mail only on a pinned M365 registration");
  const rename = v["rename-stage"];
  const [legacy, title] = stageNames[kind];
  const displayName = title + " (Stage)";
  const applicationId = v["application-object-id"], principalId = v["principal-object-id"];
  if (rename) {
    check(client && !verify && !upgrade && !prepare && (name === legacy || name === title + " (Staging)"),
      "Rename requires a dedicated legacy stage registration");
    check(new Set([client, guid(applicationId), guid(principalId)]).size === 3, "Pin distinct stage object IDs");
  } else {
    check(applicationId === undefined && principalId === undefined, "Object pins require --rename-stage");
  }
  const mode = prepare ? "tenant" : v.consent;
  const needsManifest = prepare || (rename && !api);
  if (needsManifest || manifest !== undefined) {
    const verifyManifest = verify && (mode === "tenant" || (mode === "individual-catalog" && manifest === "mail"));
    const fixedMail = kind === "m365" && (manifest === "mail-read" || manifest === "mail");
    check((needsManifest || verifyManifest) && (manifest === "catalog" || fixedMail),
      "Choose a reviewed --manifest for the pinned client");
  }
  if (prepare) {
    check(client && !api && !verify && !upgrade && v.consent === undefined && apply === undefined,
      "Admin consent preparation requires an existing Web client and is read-only");
  } else if (verify || upgrade) {
    check(mode === "tenant" || (mode === "individual-read" && upgrade !== "mail") ||
      (mode === "individual-catalog" && (verify || upgrade === "mail")),
      "Choose an explicit --consent mode for verification or upgrade");
  } else {
    check(mode === undefined, "Use --consent only for verification or upgrade");
  }
  const individual = mode === "individual-read" || mode === "individual-catalog";
  check((kind === "ferry") === !!backend && backend !== graph && client !== graph && (!client || client !== backend),
    "Only ferry needs a separate --backend-app-id");
  if (verify) {
    check(!api && client && apply === undefined && name === undefined, "Consent verification requires a client and is read-only");
  } else {
    check(name && /^[a-zA-Z0-9][a-zA-Z0-9 ._()-]{0,99}$/.test(name), "Expected a dedicated --name");
  }
  if (api) {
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
  const me = record(await rest(individual || rename ? "me?$select=id,userType" : "me?$select=id"));
  check(me.id === operator, "Wrong Azure operator");
  if (individual || rename) check(me.userType === "Member", "A verified member is required");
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
  if (!api && (!verify || showLabel)) {
    const organizations = await list("organization?$select=id,displayName");
    const org = organizations[0];
    check(organizations.length === 1 && org?.id === tenant, "Wrong or ambiguous tenant directory");
    const label = org.displayName;
    check(typeof label === "string" && label.length <= 128 && label.trim() === label &&
      /[\p{L}\p{N}]/u.test(label) && !/[\p{Cc}\p{Cf}\p{Cs}\p{Zl}\p{Zp}]/u.test(label) &&
      !/[a-f0-9]{8}(?:-?[a-f0-9]{4}){3}-?[a-f0-9]{12}/i.test(label), "Missing or unsafe tenant display name");
    tenantLabel = label;
  }

  const previous = upgrade === "mail-read" ? mailRead : upgrade === "mail" ? mail : undefined;
  let scopes = identity;
  if (kind === "m365") {
    if (manifest === "mail-read" || (verify && mode === "individual-read")) scopes = mailRead;
    else if (manifest === "mail") scopes = mail;
    else scopes = [...identity, ...(await import("@m365mcp/graph/src/catalog.ts")).delegatedScopes];
  }
  const additions = reviewedAdditions(previous ?? identity, scopes);
  const resources = api ? [] : [{ appId: graph, scopes }];
  if (backend) resources.push({ appId: backend, scopes: mode === "individual-read" ? ["Fixture.Read"] : fixture.map(s => s.value) });
  const consent = new Map<string, string[]>();
  const requiredResourceAccess = await Promise.all(resources.map(async ({ appId, scopes }) => {
    const sp = record(await rest(`servicePrincipals(appId='${appId}')?$select=id,appId,accountEnabled,appOwnerOrganizationId,oauth2PermissionScopes`));
    check(sp.appId === appId && sp.accountEnabled === true, "Wrong or disabled resource");
    const exposed = rows(sp.oauth2PermissionScopes);
    if (appId === backend) check((verify || sp.appOwnerOrganizationId === tenant) && matches(exposed, fixture),
      "Unexpected backend owner or scope definitions");
    consent.set(guid(sp.id), previous ?? scopes);
    const resourceAccess = scopes.map(scope => {
      const found = exposed.filter(s => s.value === scope && s.isEnabled === true);
      check(found.length === 1, "Missing or ambiguous delegated scope " + scope);
      return { id: guid(found[0]?.id), type: "Scope" };
    });
    check(new Set(resourceAccess.map(r => r.id)).size === scopes.length, "Ambiguous delegated permission IDs");
    return { resourceAppId: appId, resourceAccess };
  }));

  const priorAccess = previous && requiredResourceAccess.map(({ resourceAppId, resourceAccess }) => ({
    resourceAppId, resourceAccess: resourceAccess.filter((_, i) => previous.some(scope => scope === scopes[i])),
  }));
  const redirectUris = api ? [] : [origin + "/oauth/callback"];
  async function principal(appId: string) {
    const sp = await find("servicePrincipals", `appId eq '${appId}'`,
      "id,appId,displayName,appOwnerOrganizationId,servicePrincipalType,accountEnabled,appRoles,keyCredentials,passwordCredentials,replyUrls");
    if (!sp) return;
    if (rename) check(sp.id === principalId && (sp.displayName === name || sp.displayName === displayName),
      "Unexpected stage service principal ID or display name");
    check(matches(sp, { appId, servicePrincipalType: "Application", accountEnabled: true,
      appRoles: [], keyCredentials: [], passwordCredentials: [] }) && (verify || sp.appOwnerOrganizationId === tenant),
      "Unexpected service principal");
    check(matches(sp.replyUrls, redirectUris), "Unexpected service principal reply URLs");
    const path = "servicePrincipals/" + guid(sp.id);
    if (!verify) check((await list(path + "/owners?$select=id")).every(o => o.id === operator), "Unexpected service principal owner");
    check(!(await list(path + "/appRoleAssignments")).length, "Application permissions are forbidden");
    const approved = new Set<string>();
    const grants: string[] = [];
    const users = new Set<string>();
    let priorGrant = false;
    for (const grant of await list(path + "/oauth2PermissionGrants")) {
      const resource = guid(grant.resourceId), allowed = consent.get(resource);
      check(grant.clientId === sp.id && allowed && typeof grant.scope === "string", "Unexpected delegated grant");
      const names = grant.scope.trim().split(/\s+/);
      check(names.every(s => allowed.includes(s)), "Unexpected delegated scope");
      if (!individual && grant.consentType === "Principal") {
        if (rename) check(grant.principalId === operator, "Unexpected stage member");
        const key = resource + "/" + guid(grant.principalId);
        check(!users.has(key) && new Set(names).size === names.length, "Duplicate individual consent");
        users.add(key);
      } else {
        check(individual ? grant.consentType === "Principal" && grant.principalId === operator
          : grant.consentType === "AllPrincipals" && grant.principalId === null, "Unexpected consent principal");
        check(!approved.has(resource), "Duplicate delegated grant");
        if ((prepare || verify || upgrade || rename) && !matches(names, allowed)) {
          check(prepare && kind === "m365" && (matches(names, mailRead) || matches(names, mail)),
            individual ? "Incomplete individual consent" : "Incomplete tenant consent");
          priorGrant = true;
        }
        approved.add(resource);
      }
      grants.push(fingerprint([grant.id, resource, grant.consentType, grant.principalId, names.sort()]));
    }
    if (verify || upgrade) check(approved.size === resources.length, individual ? "Missing individual consent" : "Missing tenant consent");
    if (prepare || rename) check(!approved.size || approved.size === resources.length, "Partial tenant consent. Reconcile before proceeding");
    return { grantCount: grants.length, consentFingerprint: fingerprint(grants.sort()),
      ...(rename && { principalName: sp.displayName }),
      ...(prepare && {
        servicePrincipalId: sp.id, verifiedConsent: approved.size === resources.length && !priorGrant,
        adminConsent: priorGrant ? "upgrade-required" : approved.size ? "already-approved" : "approval-required",
      }) };
  }

  const target = { tenant, subscription, operator, kind, name, client, origin, issuer, subject, resources, consentMode: mode, manifest,
    ...(rename && { applicationId, principalId, displayName }),
    ...(upgrade && { upgradeFrom: upgrade, previous, additions }) };
  if (verify) {
    const current = client && await principal(client);
    check(current, "Missing client service principal");
    return { ...target, ...current, verifiedConsent: true, ...(showLabel && { tenantLabel }) };
  }

  const acct = [{ name: "acct", essential: false, source: null, additionalProperties: [] }];
  const registration = {
    displayName: name, tags: ["m365mcp-setup-" + kind], signInAudience: "AzureADMultipleOrgs",
    isFallbackPublicClient: false, servicePrincipalLockConfiguration: { isEnabled: true, allProperties: true },
    web: { redirectUris,
      implicitGrantSettings: { enableAccessTokenIssuance: false, enableIdTokenIssuance: false } },
    publicClient: { redirectUris: [] }, spa: { redirectUris: [] },
    optionalClaims: { idToken: api ? [] : acct, accessToken: api ? acct : [], saml2Token: [] },
    api: { acceptMappedClaims: false, requestedAccessTokenVersion: 2, oauth2PermissionScopes: api ? fixture : [],
      knownClientApplications: [], preAuthorizedApplications: [] },
    requiredResourceAccess,
  };
  type Change = { method: "POST" | "PATCH"; path: string; body: object };
  const empty: Awaited<ReturnType<typeof principal>> = { grantCount: 0, consentFingerprint: fingerprint([]) };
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
    if (rename) {
      check(app.id === applicationId && (app.displayName === name || app.displayName === displayName),
        "Unexpected stage registration ID or display name");
      if (app.displayName !== displayName) changes.push({ method: "PATCH", path, body: { displayName } });
    }
    for (const [key, value] of Object.entries(registration)) {
      if ((rename && key === "displayName") || matches(app[key], value)) continue;
      check(key === "requiredResourceAccess" && priorAccess && matches(app[key], priorAccess), "Registration drift in " + key);
      changes.push({ method: "PATCH", path, body: { requiredResourceAccess } });
    }
    check((await list(path + "/owners?$select=id")).every(o => o.id === operator), "Unexpected app owner");
    const identifierUris = api ? ["api://" + id] : [];
    if (!matches(app.identifierUris, identifierUris)) {
      check(!rename && api && matches(app.identifierUris, []), "Unexpected resource identifier");
      changes.push({ method: "PATCH", path, body: { identifierUris } });
    }
    const current = await principal(id);
    if (rename) {
      check(current, "Missing stage service principal");
      if (current.principalName !== displayName) {
        changes.push({ method: "PATCH", path: "servicePrincipals/" + principalId, body: { displayName } });
      }
    }
    if (!current) changes.push({ method: "POST", path: "servicePrincipals", body: { appId: id } });
    const credentials = await list(path + "/federatedIdentityCredentials");
    if (upgrade || (rename && !api)) check(current && credentials.length === 1, "Change requires existing service principal and trust");
    if (api || !issuer) check(!credentials.length, "Unexpected federated credential");
    else {
      const trust = { name: "cloudflare-worker", issuer, subject, audiences: ["api://AzureADTokenExchange"] };
      if (credentials.length) check(matches(credentials, [trust]), "Unexpected federated trust");
      else changes.push({ method: "POST", path: path + "/federatedIdentityCredentials", body: trust });
    }
    return { ...(current ?? empty), changes };
  }

  const plan = { ...target, ...await inspect(client) };
  const { changes, consentFingerprint } = plan;
  if (prepare) {
    check(!changes.length && "adminConsent" in plan && plan.adminConsent, "Finalize and verify the registration before admin consent");
    if (!interactive || ci || plan.adminConsent === "already-approved") return plan;
    check(client && redirectUris[0], "Missing consent target");
    const url = new URL("https://login.microsoftonline.com/" + tenant + "/v2.0/adminconsent");
    url.search = new URLSearchParams({
      client_id: client, redirect_uri: redirectUris[0], scope: "https://graph.microsoft.com/.default",
      state: "admin." + randomBytes(32).toString("base64url"),
    }).toString();
    return { ...plan, adminConsentUrl: url.href };
  }
  const digest = fingerprint(plan);
  if (apply === undefined) return changes.length ? { ...plan, digest } : plan;
  check(changes.length && apply === digest, "No changes or review digest mismatch");
  let id = client;
  for (const [index, change] of changes.entries()) {
    if (client && (rename || upgrade || change.path.endsWith("/federatedIdentityCredentials"))) {
      const latest = await inspect(client);
      // Entra can synchronize the service principal after updating the application.
      if (rename && index && !latest.changes.length && latest.consentFingerprint === consentFingerprint) break;
      check(latest.consentFingerprint === consentFingerprint && matches(latest.changes, changes.slice(index)),
        "Registration or consent changed before write. Review again without --apply");
    }
    const result = await rest(change.path, change.method, change.body);
    if (change.path === "applications") id = guid(record(result).appId);
  }
  const pending = await inspect(id);
  check(pending.consentFingerprint === consentFingerprint && (!client || !pending.changes.length), "Incomplete readback. Review again without --apply");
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
