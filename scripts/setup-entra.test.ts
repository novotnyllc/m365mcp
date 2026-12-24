import assert from "node:assert/strict";
import { test } from "node:test";
import { delegatedScopes, levelScopes } from "@m365mcp/graph/src/scopes.ts";
import { setup } from "./setup-entra.ts";

const id = (i: number) => `00000000-0000-4000-8000-${String(i).padStart(12, "0")}`;
const subscription = id(1), tenant = id(2), operator = id(3), graph = "00000003-0000-0000-c000-000000000000";
const flags = ["--subscription", subscription, "--tenant", tenant, "--operator", operator, "--level", "elevated"];
const worker = ["--issuer", "https://oidc.cloudflare.com/accounts/" + "a".repeat(32), "--subject", "worker:" + id(9)];
const graphScopes = ["openid", "profile", "offline_access", ...delegatedScopes];
const admin = ["--prepare-admin-consent"];
const tenantGrant = { id: "grant", clientId: id(21), resourceId: id(4), consentType: "AllPrincipals", principalId: null };
type Row = Record<string, unknown>;

function directory() {
  const writes: string[] = [], applications: Row[] = [], principals: Row[] = [];
  const credentials: Row[] = [], grants: Row[] = [], roles: Row[] = [];
  const account = { id: subscription, tenantId: tenant, environmentName: "AzureCloud", user: { type: "user" }, state: "Enabled" };
  const me = { id: operator, userType: "Member" };
  const organizations: Row[] = [{ id: tenant, displayName: "North Example" }];
  const token = { subscription, tenant, tokenType: "Bearer", accessToken: "synthetic-credential" };
  const exposed = graphScopes.map((value, i) => ({ value, id: id(i + 100), isEnabled: true }));
  function run(args: string[]): unknown {
    assert.deepEqual(args.slice(-5), ["--subscription", subscription, "--only-show-errors", "-o", "json"]);
    if (args[1] === "show") return account;
    assert.deepEqual(args.slice(0, -5), ["account", "get-access-token", "--resource-type", "ms-graph"]);
    return token;
  }
  async function send(input: string, init: RequestInit) {
    assert.equal(init.redirect, "error");
    assert.equal(new Headers(init.headers).get("Authorization"), "Bearer synthetic-credential");
    const data = graphRequest(new URL(input), init);
    return data === null ? new Response(null, { status: 204 }) : Response.json(data);
  }
  function graphRequest(url: URL, init: RequestInit) {
    assert.equal(url.origin, "https://graph.microsoft.com");
    const path = url.pathname.slice("/v1.0/".length);
    if (init.method !== "GET") {
      writes.push(path);
      assert.equal(typeof init.body, "string");
      const body = JSON.parse(String(init.body));
      if (path === "applications") {
        const app = { id: id(10), appId: id(11), keyCredentials: [], passwordCredentials: [], appRoles: [], identifierUris: [], ...body };
        applications.push(app);
        return app;
      }
      if (path === "servicePrincipals") {
        const web = applications[0]!.web;
        assert.ok(web && typeof web === "object" && "redirectUris" in web);
        principals.push({ ...body, displayName: applications[0]!.displayName, id: id(21), replyUrls: web.redirectUris, appOwnerOrganizationId: tenant, servicePrincipalType: "Application",
          accountEnabled: true, keyCredentials: [], passwordCredentials: [], appRoles: [] });
      } else {
        assert.equal(path, "applications/" + id(10) + "/federatedIdentityCredentials");
        credentials.push(body);
      }
      return null;
    }
    if (path === "organization") {
      assert.equal(url.search, "?$select=id,displayName");
      return { value: organizations };
    }
    if (path === "me") return url.searchParams.get("$select") === "id,userType" ? me : { id: me.id };
    if (path === "applications") return { value: applications };
    if (path === "servicePrincipals") {
      assert.ok(url.searchParams.get("$select")?.split(",").includes("replyUrls"));
      return { value: principals };
    }
    if (path === `servicePrincipals(appId='${graph}')`) {
      return { id: id(4), appId: graph, accountEnabled: true, oauth2PermissionScopes: exposed };
    }
    if (path.endsWith("/federatedIdentityCredentials")) return { value: credentials };
    if (path.endsWith("/owners")) return { value: [{ id: operator }] };
    if (path.endsWith("/appRoleAssignments")) return { value: roles };
    if (path.endsWith("/oauth2PermissionGrants")) return { value: grants };
    assert.fail(path);
  }
  return { run, send, account, me, organizations, token, exposed, applications, principals, credentials, grants, roles, writes };
}

async function provision() {
  const d = directory();
  const create = [...flags, "--name", "Test", "--origin", "https://mcp.example.org"];
  const client = ["--client-id", id(11)];
  const finalize = [...create, ...client, ...worker];
  for (const args of [create, finalize]) {
    const before = d.writes.length;
    const plan = await setup(args, d);
    assert.ok("digest" in plan);
    await assert.rejects(setup([...args, "--apply", "wrong"], d), /digest mismatch/);
    assert.equal(d.writes.length, before);
    const result = await setup([...args, "--apply", plan.digest], d);
    assert.equal(result.client, id(11));
  }
  const before = d.writes.length;
  const plan = await setup(finalize, d);
  assert.ok("changes" in plan);
  assert.deepEqual(plan.changes, []);
  assert.equal(d.writes.length, before);
  return { ...d, create, finalize, verify: [...flags, ...client, "--origin", "https://mcp.example.org", "--verify-consent", "--consent", "tenant"], resources: plan.resources };
}

test("M365 pins the catalog, confidential Web client and only the observed Worker", async () => {
  const d = await provision();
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
  await assert.rejects(setup(d.create, d), /Name already/);
  const app = d.applications[0]!;
  for (const drift of [{ keyCredentials: [{}] }, { passwordCredentials: [{}] }, { appRoles: [{}] },
    { isFallbackPublicClient: true }, { spa: { redirectUris: ["https://evil.example"] } }, { requiredResourceAccess: [] }]) {
    d.applications[0] = { ...app, ...drift };
    await assert.rejects(setup(d.finalize, d), /drift|credentials/);
  }
  d.applications[0] = app;
  d.credentials.push(d.credentials[0]!);
  await assert.rejects(setup(d.finalize, d), /trust/);
  d.credentials.pop();
  d.credentials[0]!.audiences = ["api://AzureADTokenExchange", "another"];
  await assert.rejects(setup(d.finalize, d), /trust/);
  d.roles.push({});
  await assert.rejects(setup(d.finalize, d), /Application permissions/);
  assert.equal(d.writes.length, 3);
});

test("reject account, operator, callback, preview and scope drift before writes", async () => {
  const d = directory();
  const args = [...flags, "--name", "Sample", "--origin"];
  await assert.rejects(setup([...args, "http://mcp.example.org"], d), /HTTPS/);
  args.push("https://mcp.example.org");
  await assert.rejects(setup([...args, "--client-id", id(11), ...worker.slice(0, 3), "worker:x:preview:y"], d), /Worker/);
  await assert.rejects(setup(args.map(s => s === operator ? id(90) : s), d), /Wrong Azure/);
  d.account.tenantId = id(42);
  await assert.rejects(setup(args, d), /Wrong Azure/);
  d.account.tenantId = tenant;
  d.exposed.find(scope => scope.value === "Mail.Read")!.isEnabled = false;
  await assert.rejects(setup(args, d), /Mail.Read/);
  assert.deepEqual(d.writes, []);
});

test("require complete discovery and fresh readback after a reported write", async () => {
  const d = await provision();
  const partial = async (url: string, init: RequestInit) =>
    url.includes("/owners?") ? Response.json({ value: [], "@odata.nextLink": "more" }) : d.send(url, init);
  await assert.rejects(setup(d.finalize, { ...d, send: partial }), /Incomplete directory/);
  d.credentials.pop();
  const plan = await setup(d.finalize, d);
  assert.ok("digest" in plan);
  const unchanged = async (url: string, init: RequestInit) =>
    init.method === "POST" ? new Response(null, { status: 204 }) : d.send(url, init);
  await assert.rejects(setup([...d.finalize, "--apply", plan.digest], { ...d, send: unchanged }), /Incomplete readback/);
});

test("bind one in-memory token to the chosen non-default subscription and redact failures", async () => {
  const args = [...flags, "--name", "Test", "--origin", "https://mcp.example.org"];
  const d = directory();
  Object.assign(d.account, { isDefault: false });
  let sent = 0;
  const send = async () => { sent++; throw new Error(d.token.accessToken); };
  for (const mismatch of [{ tenant: id(90) }, { subscription: id(90) }]) {
    const run = (argv: string[]) => argv[1] === "show" ? d.run(argv) : { ...d.token, ...mismatch };
    await assert.rejects(setup(args, { run, send }), /Wrong Azure token context/);
  }
  assert.equal(sent, 0);
  await assert.rejects(setup(args, { ...d, send }), error =>
    error instanceof Error && error.message.startsWith("Graph GET failed") && !error.message.includes(d.token.accessToken));
  assert.equal(sent, 1);
  let acquired = 0;
  const plan = await setup(args, { ...d, run(argv) {
    if (argv[1] === "get-access-token") acquired++;
    return d.run(argv);
  } });
  assert.equal(acquired, 1);
  assert.ok(!JSON.stringify(plan).includes(d.token.accessToken));
});

test("service principal reply URLs must match during trust and consent checks", async () => {
  const d = await provision();
  d.credentials.pop();
  const plan = await setup(d.finalize, d);
  assert.ok("digest" in plan);
  d.principals[0]!.replyUrls = ["https://mcp.example.org/oauth/callback", "https://extra.example.org/oauth/callback"];
  await assert.rejects(setup([...d.finalize, "--apply", plan.digest], d), /reply URLs/);
  await assert.rejects(setup(d.verify, d), /reply URLs/);
  assert.equal(d.credentials.length, 0);
});

test("grant changes invalidate approval without exposing principal IDs or depending on order", async () => {
  const d = await provision();
  d.credentials.pop();
  const plan = await setup(d.finalize, d);
  assert.ok("digest" in plan);
  const grant = { id: "test", clientId: id(21), consentType: "AllPrincipals", principalId: null, resourceId: id(4), scope: graphScopes.join(" ") };
  d.grants.push(grant);
  await assert.rejects(setup([...d.finalize, "--apply", plan.digest], d), /digest mismatch/);
  d.grants.push({ ...grant, consentType: "Principal", principalId: id(91) });
  const next = await setup(d.finalize, d);
  assert.ok("digest" in next && next.grantCount === 2 && !JSON.stringify(next).includes(id(91)));
  d.grants.reverse();
  grant.scope = graphScopes.toReversed().join(" ");
  assert.deepEqual(await setup(d.finalize, d), next);
  d.grants[0]!.principalId = id(92);
  await assert.rejects(setup([...d.finalize, "--apply", next.digest], d), /digest mismatch/);
  assert.equal(d.credentials.length, 0);
});

test("recheck grants between service principal creation and attaching trust", async () => {
  const d = await provision();
  d.credentials.pop();
  d.principals.pop();
  const plan = await setup(d.finalize, d);
  assert.ok("digest" in plan);
  const send = async (url: string, init: RequestInit) => {
    const response = await d.send(url, init);
    if (init.method === "POST" && url.endsWith("/servicePrincipals")) {
      d.grants.push({ id: "test", clientId: id(21), consentType: "AllPrincipals", principalId: null, resourceId: id(4), scope: "User.Read" });
    }
    return response;
  };
  await assert.rejects(setup([...d.finalize, "--apply", plan.digest], { ...d, send }), /before write/);
  assert.equal(d.credentials.length, 0);
});

test("prepare only in private for an exact unapproved app, and read back matching tenant consent", async () => {
  const d = await provision();
  d.writes.length = 0;
  const args = [...d.finalize, ...admin];
  const terminal = { ...d, interactive: true };
  const pending = await setup(args, terminal);
  assert.ok("adminConsentUrl" in pending);
  assert.equal(pending.adminConsent, "approval-required");
  assert.equal(pending.verifiedConsent, false);
  assert.equal(pending.servicePrincipalId, id(21));
  const url = new URL(pending.adminConsentUrl);
  assert.equal(url.origin + url.pathname, `https://login.microsoftonline.com/${tenant}/v2.0/adminconsent`);
  assert.equal(url.searchParams.size, 4);
  assert.equal(url.searchParams.get("client_id"), id(11));
  assert.equal(url.searchParams.get("scope"), "https://graph.microsoft.com/.default");
  assert.equal(url.searchParams.get("redirect_uri"), "https://mcp.example.org/oauth/callback");
  assert.match(url.searchParams.get("state")!, /^admin\.[a-zA-Z0-9_-]{43}$/);
  const repeated = await setup(args, terminal);
  assert.ok("adminConsentUrl" in repeated && repeated.adminConsentUrl !== pending.adminConsentUrl);
  assert.ok(!("adminConsentUrl" in await setup(args, d)));
  assert.ok(!("adminConsentUrl" in await setup(args, { ...terminal, ci: true })));
  await assert.rejects(setup([...args, "--apply", "forbidden"], terminal), /read-only/);
  await assert.rejects(setup([...args, "--verify-consent"], terminal), /read-only/);
  await assert.rejects(setup(d.verify, d), /Missing tenant consent/);
  d.grants.push({ ...tenantGrant, scope: graphScopes.join(" ") });
  const approved = await setup(args, terminal);
  assert.ok("adminConsent" in approved && approved.adminConsent === "already-approved" && approved.verifiedConsent);
  assert.ok(!("adminConsentUrl" in approved));
  assert.ok("verifiedConsent" in await setup(d.verify, d));
  assert.deepEqual(d.writes, []);
});

test("no admin link for wrong tenant, app, trust, roles or nonfinal registration", async () => {
  const d = await provision();
  d.writes.length = 0;
  const args = [...d.finalize, ...admin];
  const terminal = { ...d, interactive: true };
  await assert.rejects(setup(args.map(s => s === tenant ? id(80) : s), terminal), /Wrong Azure/);
  await assert.rejects(setup(args.map(s => s === id(11) ? id(81) : s), terminal), /Missing app/);
  await assert.rejects(setup(args.map(s => s === worker[3] ? "worker:another" : s), terminal), /trust/);
  d.roles.push({});
  await assert.rejects(setup(args, terminal), /Application permissions/);
  d.roles.pop();
  d.credentials.pop();
  await assert.rejects(setup(args, terminal), /Finalize/);
  d.applications[0]!.appRoles = [{}];
  await assert.rejects(setup(args, terminal), /roles/);
  assert.deepEqual(d.writes, []);
});

test("enroll client display names only with one safe directory name and leave the label out of plans", async () => {
  const d = directory();
  const name = "Connector for M365 (Stage)";
  const args = [...flags, "--name", name, "--origin", "https://broker.example.org"];
  const plan = await setup(args, d);
  assert.ok("digest" in plan);
  assert.equal(plan.name, name);
  assert.ok(!JSON.stringify(plan).includes("North Example"));
  for (const displayName of [undefined, "", " ", "...", "x".repeat(129), tenant, id(77).toUpperCase(),
    "x\u0000y", "x\u202ey", "x\u2066y", "x\u2028y", "x\u2029y", "x\ud800"]) {
    d.organizations[0] = { id: tenant, displayName };
    await assert.rejects(setup([...args, "--apply", plan.digest], d), { message: "Missing or unsafe tenant display name" });
  }
  d.organizations[0] = { id: id(91), displayName: "Wrong Example" };
  await assert.rejects(setup(args, d), /Wrong or ambiguous tenant/);
  d.organizations.unshift({ id: tenant, displayName: "North Example" });
  await assert.rejects(setup(args, d), /Wrong or ambiguous tenant/);
  assert.deepEqual(d.writes, []);
});

test("reveal the pinned directory label only in an explicit private readback after approval", async () => {
  const d = await provision();
  d.writes.length = 0;
  const args = [...d.verify, "--show-tenant-label"];
  const terminal = { ...d, interactive: true };
  await assert.rejects(setup(args, terminal), /Missing tenant consent/);
  d.grants.push({ ...tenantGrant, scope: graphScopes.join(" ") });
  await assert.rejects(setup(args, d), /private terminal/);
  await assert.rejects(setup(args, { ...terminal, ci: true }), /private terminal/);
  await assert.rejects(setup([...d.finalize, "--show-tenant-label"], terminal), /private terminal/);
  const north = await setup(args, terminal);
  assert.ok("tenantLabel" in north && north.tenantLabel === "North Example");
  const other = id(99);
  d.account.tenantId = other;
  d.token.tenant = other;
  const second = args.map(arg => arg === tenant ? other : arg);
  await assert.rejects(setup(second, terminal), /Wrong or ambiguous tenant/);
  d.organizations[0] = { id: other, displayName: "南の組織" };
  const south = await setup(second, terminal);
  assert.ok("tenantLabel" in south && south.tenantLabel === "南の組織" && south.tenant === other);
  d.organizations.length = 0;
  await assert.rejects(setup(second, terminal), /Wrong or ambiguous tenant/);
  const plain = await setup(second.slice(0, -1), terminal);
  assert.ok("verifiedConsent" in plain && plain.verifiedConsent && !("tenantLabel" in plain));
  assert.deepEqual(d.writes, []);
});

test("grant verification is independent of home registration, callback and Worker trust drift", async () => {
  const d = await provision();
  d.grants.push({ ...tenantGrant, scope: graphScopes.join(" ") });
  d.writes.length = 0;
  const verify = d.verify;
  const home = [...d.finalize, "--verify-registration"];
  const grants = await setup(verify, d);
  assert.partialDeepStrictEqual(grants, { verification: "delegated-grants-only", homeTenant: tenant,
    servicePrincipalId: id(21), verifiedConsent: true, homeRegistrationVerified: false });
  const registration = await setup(home, d);
  assert.partialDeepStrictEqual(registration, { verification: "home-registration-only", homeTenant: tenant,
    servicePrincipalId: id(21), homeRegistrationVerified: true, changes: [] });
  assert.ok(!("verifiedConsent" in registration) && !("adminConsentUrl" in registration));
  const app = d.applications[0]!;
  for (const change of [{ requiredResourceAccess: [] }, { web: { redirectUris: [] } }]) {
    d.applications[0] = { ...app, ...change };
    assert.deepEqual(await setup(verify, d), grants);
    await assert.rejects(setup(home, d), /Registration drift/);
  }
  d.applications[0] = app;
  d.credentials[0]!.subject = "worker:sibling";
  assert.deepEqual(await setup(verify, d), grants);
  await assert.rejects(setup(home, d), /federated trust/);
  d.credentials.length = 0;
  await assert.rejects(setup(home, d), /Finalize/);
  assert.deepEqual(await setup(verify, d), grants);
  d.applications.length = 0;
  await assert.rejects(setup(home, d), /Missing app/);
  assert.deepEqual(d.writes, []);
});

test("a customer can verify grants without reading home objects but cannot attest the registration", async () => {
  const d = await provision();
  const customer = id(88);
  d.account.tenantId = d.token.tenant = customer;
  d.organizations[0] = { id: customer, displayName: "Example Consumer" };
  d.grants.push({ ...tenantGrant, id: "granted", scope: " " + graphScopes.join(" ") + " " });
  d.writes.length = 0;
  let homeRequests = 0;
  const send = async (url: string, init: RequestInit) => {
    if (url.includes("/applications") || url.includes("/owners") || url.includes("/federatedIdentityCredentials")) {
      homeRequests++;
      return new Response(null, { status: 403 });
    }
    return d.send(url, init);
  };
  const local = (args: string[]) => args.map(arg => arg === tenant ? customer : arg);
  const verify = local(d.verify);
  const grants = await setup(verify, { ...d, send });
  assert.partialDeepStrictEqual(grants, { tenant: customer, homeTenant: tenant,
    verification: "delegated-grants-only", verifiedConsent: true, homeRegistrationVerified: false });
  assert.equal(homeRequests, 0);
  await assert.rejects(setup(local([...d.finalize, "--verify-registration"]), { ...d, send }), /Graph GET failed/);
  assert.equal(homeRequests, 1);
  d.grants.length = 0;
  await assert.rejects(setup(verify, { ...d, send }), /Missing tenant consent/);
  assert.deepEqual(d.writes, []);
});

test("pinned home verification never writes, prompts for consent or substitutes for a missing grant", async () => {
  const d = await provision();
  const args = [...d.finalize, "--verify-registration"];
  const terminal = { ...d, interactive: true };
  d.writes.length = 0;
  const result = await setup(args, terminal);
  assert.partialDeepStrictEqual(result, { verification: "home-registration-only", homeRegistrationVerified: true });
  assert.ok(!("adminConsentUrl" in result) && !("verifiedConsent" in result));
  const pending = await setup([...d.finalize, ...admin], d);
  assert.partialDeepStrictEqual(pending, { homeRegistrationVerified: true, verifiedConsent: false });
  await assert.rejects(setup(d.verify, d), /Missing tenant consent/);
  for (const extra of [["--apply", "anything"], ["--verify-consent"], ["--prepare-admin-consent"], ["--consent", "tenant"]]) {
    await assert.rejects(setup([...args, ...extra], d), /read-only/);
  }
  d.principals.length = 0;
  await assert.rejects(setup(args, d), /Finalize/);
  assert.deepEqual(d.writes, []);
});

test("only the full delegated tenant grant is accepted, including all identity scopes", async () => {
  assert.equal(delegatedScopes.length, 54);
  assert.ok(delegatedScopes.includes("User.Read"));
  const d = await provision();
  d.writes.length = 0;
  const grant = { ...tenantGrant, scope: graphScopes.join(" ") };
  d.grants.push(grant);
  const verified = await setup(d.verify, d);
  assert.equal(verified.scopeFingerprint, (await setup(d.finalize, d)).scopeFingerprint);
  for (const scope of [graphScopes.slice(1).join(" "), grant.scope + " Unknown", grant.scope + " User.Read",
    grant.scope.replace(" ", "\t"), ""]) {
    d.grants[0] = { ...grant, scope };
    await assert.rejects(setup(d.verify, d), /Incomplete tenant consent|Unexpected delegated scope/);
  }
  d.grants[0] = { ...grant, consentType: "Principal", principalId: operator };
  await assert.rejects(setup(d.verify, d), /Missing tenant consent/);
  await assert.rejects(setup(d.verify.slice(0, -2), d), /--consent tenant/);
  assert.deepEqual(d.writes, []);
});

test("a level registers only its own permissions, and is never assumed", async () => {
  const args = (level?: string) => [...flags.slice(0, -2), ...(level === undefined ? [] : ["--level", level]),
    "--name", "Sample (Read-only)", "--origin", "https://mcp.example.org"];
  const d = directory();
  for (const [level, scopes] of Object.entries(levelScopes)) {
    const plan = await setup(args(level), d);
    assert.ok("changes" in plan);
    const [resource] = (plan.changes[0]!.body as { requiredResourceAccess: { resourceAccess: { id: string; type: string }[] }[] }).requiredResourceAccess;
    assert.deepEqual(resource!.resourceAccess.map(({ id: found }) => graphScopes.find((_, i) => id(i + 100) === found)).slice(3), scopes);
    assert.ok(resource!.resourceAccess.length === scopes.length + 3 && resource!.resourceAccess.every(({ type }) => type === "Scope"));
    assert.deepEqual(plan.resources[0]!.scopes.slice(3), scopes);
  }
  for (const level of [undefined, "", "admin", "toString"]) await assert.rejects(setup(args(level), d), /--level/);
  assert.deepEqual(d.writes, []);
});
