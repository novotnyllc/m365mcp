import assert from "node:assert/strict";
import { test } from "node:test";
import { setup } from "./setup-entra.ts";

const id = (i: number) => `00000000-0000-4000-8000-${String(i).padStart(12, "0")}`;
const subscription = id(1), tenant = id(2), operator = id(3), graph = "00000003-0000-0000-c000-000000000000";
const flags = ["--subscription", subscription, "--tenant", tenant, "--operator", operator];
const worker = ["--issuer", "https://oidc.cloudflare.com/accounts/" + "a".repeat(32), "--subject", "worker:" + id(9)];
const graphScopes = ["openid", "profile", "offline_access", "User.Read", "Mail.Read"];
const fixtureScopes = ["Fixture.Read", "Fixture.Write"];
type Row = Record<string, unknown>;

function directory() {
  const writes: string[] = [], applications: Row[] = [], principals: Row[] = [];
  const credentials: Row[] = [], grants: Row[] = [], roles: Row[] = [];
  const account = { id: subscription, tenantId: tenant, environmentName: "AzureCloud", user: { type: "user" }, state: "Enabled" };
  const exposed = graphScopes.map((value, i) => ({ value, id: id(i + 100), isEnabled: true }));
  function run(args: string[]): unknown {
    assert.deepEqual(args.slice(-5), ["--subscription", subscription, "--only-show-errors", "-o", "json"]);
    if (args[0] === "account") return account;
    assert.equal(args[0], "rest");
    const url = new URL(args[4]!);
    assert.equal(url.origin, "https://graph.microsoft.com");
    const path = url.pathname.slice("/v1.0/".length);
    if (args[2] !== "GET") {
      writes.push(path);
      const body = JSON.parse(args[6]!);
      if (path === "applications") {
        const app = { id: id(10), appId: id(11), keyCredentials: [], passwordCredentials: [], appRoles: [], identifierUris: [], ...body };
        applications.push(app);
        return app;
      }
      if (path === "servicePrincipals") {
        principals.push({ ...body, id: id(21), appOwnerOrganizationId: tenant, servicePrincipalType: "Application",
          accountEnabled: true, keyCredentials: [], passwordCredentials: [], appRoles: [] });
      } else if (path === "applications/" + id(10)) {
        assert.equal(args[2], "PATCH");
        Object.assign(applications[0]!, body);
      } else {
        assert.equal(path, "applications/" + id(10) + "/federatedIdentityCredentials");
        credentials.push(body);
      }
      return null;
    }
    if (path === "me") return { id: operator };
    if (path === "applications") return { value: applications };
    if (path === "servicePrincipals") return { value: principals };
    if (path === `servicePrincipals(appId='${graph}')`) {
      return { id: id(4), appId: graph, accountEnabled: true, oauth2PermissionScopes: exposed };
    }
    if (path === `servicePrincipals(appId='${id(40)}')`) {
      return { id: id(41), appId: id(40), appOwnerOrganizationId: tenant, accountEnabled: true, oauth2PermissionScopes: [
        { id: "061c7265-eab2-4e0b-901f-c524346818e3", value: "Fixture.Read", type: "Admin", isEnabled: true,
          adminConsentDisplayName: "Read the synthetic sample", adminConsentDescription: "Read the synthetic sample" },
        { id: "38528185-1ad9-4441-8a77-ac66e1165e34", value: "Fixture.Write", type: "Admin", isEnabled: true,
          adminConsentDisplayName: "Simulate a write to the synthetic sample", adminConsentDescription: "Simulate a write to the synthetic sample" },
      ] };
    }
    if (path.endsWith("/federatedIdentityCredentials")) return { value: credentials };
    if (path.endsWith("/owners")) return { value: [{ id: operator }] };
    if (path.endsWith("/appRoleAssignments")) return { value: roles };
    if (path.endsWith("/oauth2PermissionGrants")) return { value: grants };
    assert.fail(path);
  }
  return { run, account, exposed, applications, principals, credentials, grants, roles, writes };
}

async function provision(kind: string) {
  const d = directory();
  const base = [...flags, "--kind", kind, ...(kind === "ferry" ? ["--backend-app-id", id(40)] : [])];
  const create = [...base, "--name", "Test", ...(kind === "backend" ? [] : ["--origin", "https://mcp.example.org"])];
  const client = ["--client-id", id(11)];
  const finalize = [...create, ...client, ...(kind === "backend" ? [] : worker)];
  for (const args of [create, finalize]) {
    const before = d.writes.length;
    const plan = await setup(args, d.run);
    assert.ok("digest" in plan);
    await assert.rejects(setup([...args, "--apply", "wrong"], d.run), /digest mismatch/);
    assert.equal(d.writes.length, before);
    const result = await setup([...args, "--apply", plan.digest], d.run);
    assert.equal(result.client, id(11));
  }
  const before = d.writes.length;
  const plan = await setup(finalize, d.run);
  assert.ok("changes" in plan);
  assert.deepEqual(plan.changes, []);
  assert.equal(d.writes.length, before);
  return { ...d, create, finalize, verify: [...base, ...client, "--verify-consent"], resources: plan.resources };
}

test("M365 pins the catalog, confidential Web client and only the observed Worker", async () => {
  const d = await provision("m365");
  assert.deepEqual(d.resources, [{ appId: graph, scopes: graphScopes }]);
  assert.deepEqual(d.credentials, [{ name: "cloudflare-worker", issuer: worker[1], subject: worker[3],
    audiences: ["api://AzureADTokenExchange"] }]);
  assert.partialDeepStrictEqual(d.applications[0], {
    signInAudience: "AzureADMultipleOrgs", isFallbackPublicClient: false, optionalClaims: { idToken: [{ name: "acct" }] },
    web: { redirectUris: ["https://mcp.example.org/oauth/callback"],
      implicitGrantSettings: { enableAccessTokenIssuance: false, enableIdTokenIssuance: false } },
    requiredResourceAccess: [{ resourceAppId: graph, resourceAccess: graphScopes.map((_, i) => ({ id: id(i + 100), type: "Scope" })) }],
  });
  assert.equal(d.writes.length, 3);
  await assert.rejects(setup(d.create, d.run), /Name already/);
  const app = d.applications[0]!;
  for (const drift of [{ keyCredentials: [{}] }, { passwordCredentials: [{}] }, { appRoles: [{}] },
    { isFallbackPublicClient: true }, { spa: { redirectUris: ["https://evil.example"] } }, { requiredResourceAccess: [] }]) {
    d.applications[0] = { ...app, ...drift };
    await assert.rejects(setup(d.finalize, d.run), /drift|credentials/);
  }
  d.applications[0] = app;
  d.credentials.push(d.credentials[0]!);
  await assert.rejects(setup(d.finalize, d.run), /trust/);
  d.credentials.pop();
  d.credentials[0]!.audiences = ["api://AzureADTokenExchange", "another"];
  await assert.rejects(setup(d.finalize, d.run), /trust/);
  d.roles.push({});
  await assert.rejects(setup(d.finalize, d.run), /Application permissions/);
  assert.equal(d.writes.length, 3);
});

test("backend exposes v2 delegated scopes without client credentials or requested permissions", async () => {
  const d = await provision("backend");
  assert.deepEqual(d.resources, []);
  assert.deepEqual(d.credentials, []);
  assert.deepEqual(d.applications[0]?.requiredResourceAccess, []);
  assert.partialDeepStrictEqual(d.applications[0], {
    identifierUris: ["api://" + id(11)], optionalClaims: { accessToken: [{ name: "acct" }] },
    api: { requestedAccessTokenVersion: 2, oauth2PermissionScopes: fixtureScopes.map(value => ({ value, type: "Admin" })) },
  });
});

test("Ferry consent is read-only, exact per resource and independent of Graph workload scopes", async () => {
  const d = await provision("ferry");
  const oidc = graphScopes.slice(0, 3);
  assert.deepEqual(d.resources, [{ appId: graph, scopes: oidc }, { appId: id(40), scopes: fixtureScopes }]);
  const grant = { clientId: id(21), consentType: "AllPrincipals", principalId: null };
  d.grants.push({ ...grant, resourceId: id(4), scope: oidc.join(" ") });
  await assert.rejects(setup(d.verify, d.run), /Missing tenant/);
  const fixture = { ...grant, resourceId: id(41), scope: "Fixture.Read" };
  d.grants.push(fixture);
  await assert.rejects(setup(d.verify, d.run), /Incomplete/);
  fixture.scope = "Fixture.Write Fixture.Read";
  assert.ok("verifiedConsent" in await setup(d.verify, d.run));
  fixture.scope += " User.Read";
  await assert.rejects(setup(d.verify, d.run), /Unexpected delegated scope/);
  await assert.rejects(setup([...d.verify, "--apply", "x"], d.run), /read-only/);
  assert.equal(d.writes.length, 3);
});

test("reject account, operator, callback, preview and scope drift before writes", async () => {
  const d = directory();
  const args = [...flags, "--kind", "m365", "--name", "Sample", "--origin"];
  await assert.rejects(setup([...args, "http://mcp.example.org"], d.run), /HTTPS/);
  args.push("https://mcp.example.org");
  await assert.rejects(setup([...args, "--client-id", id(11), ...worker.slice(0, 3), "worker:x:preview:y"], d.run), /Worker/);
  await assert.rejects(setup(args.map(s => s === operator ? id(90) : s), d.run), /Wrong Azure/);
  d.account.tenantId = id(42);
  await assert.rejects(setup(args, d.run), /Wrong Azure/);
  d.account.tenantId = tenant;
  d.exposed[4]!.isEnabled = false;
  await assert.rejects(setup(args, d.run), /Mail.Read/);
  assert.deepEqual(d.writes, []);
});

test("require complete discovery and fresh readback after a reported write", async () => {
  const d = await provision("m365");
  const partial = (args: string[]) => args[4]?.includes("/owners?") ? { value: [], "@odata.nextLink": "more" } : d.run(args);
  await assert.rejects(setup(d.finalize, partial), /Incomplete directory/);
  d.credentials.pop();
  const plan = await setup(d.finalize, d.run);
  assert.ok("digest" in plan);
  const unchanged = (args: string[]) => args[2] === "POST" ? null : d.run(args);
  await assert.rejects(setup([...d.finalize, "--apply", plan.digest], unchanged), /Incomplete readback/);
});
