import assert from "node:assert/strict";
import { test } from "node:test";
import { delegatedScopes } from "@m365mcp/graph/src/catalog.ts";
import { reviewedAdditions, setup } from "./setup-entra.ts";

const id = (i: number) => `00000000-0000-4000-8000-${String(i).padStart(12, "0")}`;
const subscription = id(1), tenant = id(2), operator = id(3), graph = "00000003-0000-0000-c000-000000000000";
const flags = ["--subscription", subscription, "--tenant", tenant, "--operator", operator];
const worker = ["--issuer", "https://oidc.cloudflare.com/accounts/" + "a".repeat(32), "--subject", "worker:" + id(9)];
const readScopes = ["openid", "profile", "offline_access", "User.Read", "Mail.Read"];
const mailScopes = [...readScopes, "Mail.ReadWrite", "Mail.Send"];
const graphScopes = [...readScopes.slice(0, 3), ...delegatedScopes];
const fixtureScopes = ["Fixture.Read", "Fixture.Write"];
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
      } else if (path === "applications/" + id(10)) {
        assert.equal(init.method, "PATCH");
        Object.assign(applications[0]!, body);
      } else if (path === "servicePrincipals/" + id(21)) {
        assert.equal(init.method, "PATCH");
        assert.deepEqual(Object.keys(body), ["displayName"]);
        Object.assign(principals[0]!, body);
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
  return { run, send, account, me, organizations, token, exposed, applications, principals, credentials, grants, roles, writes };
}

async function provision(kind: string) {
  const d = directory();
  const base = [...flags, "--kind", kind, ...(kind === "ferry" ? ["--backend-app-id", id(40)] : [])];
  const create = [...base, "--name", "Test", ...(kind === "backend" ? [] : ["--origin", "https://mcp.example.org"])];
  const client = ["--client-id", id(11)];
  const finalize = [...create, ...client, ...(kind === "backend" ? [] : worker)];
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
  return { ...d, create, finalize, verify: [...base, ...client, "--origin", "https://mcp.example.org", "--verify-consent", "--consent", "tenant"], resources: plan.resources };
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
  await assert.rejects(setup(d.verify, d), /Missing tenant/);
  const fixture = { ...grant, resourceId: id(41), scope: "Fixture.Read" };
  d.grants.push(fixture);
  await assert.rejects(setup(d.verify, d), /Incomplete/);
  fixture.scope = "Fixture.Write Fixture.Read";
  assert.ok("verifiedConsent" in await setup(d.verify, d));
  fixture.scope += " User.Read";
  await assert.rejects(setup(d.verify, d), /Unexpected delegated scope/);
  await assert.rejects(setup([...d.verify, "--apply", "x"], d), /read-only/);
  assert.equal(d.writes.length, 3);
});

test("reject account, operator, callback, preview and scope drift before writes", async () => {
  const d = directory();
  const args = [...flags, "--kind", "m365", "--name", "Sample", "--origin"];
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
  const d = await provision("m365");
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
  const args = [...flags, "--kind", "backend", "--name", "Sample"];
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
  const d = await provision("m365");
  d.credentials.pop();
  const plan = await setup(d.finalize, d);
  assert.ok("digest" in plan);
  d.principals[0]!.replyUrls = ["https://mcp.example.org/oauth/callback", "https://extra.example.org/oauth/callback"];
  await assert.rejects(setup([...d.finalize, "--apply", plan.digest], d), /reply URLs/);
  await assert.rejects(setup(d.verify, d), /reply URLs/);
  assert.equal(d.credentials.length, 0);
  const api = await provision("backend");
  api.principals[0]!.replyUrls = ["https://extra.example.org/oauth/callback"];
  await assert.rejects(setup(api.finalize, api), /reply URLs/);
});

test("grant changes invalidate approval without exposing principal IDs or depending on order", async () => {
  const d = await provision("m365");
  d.credentials.pop();
  const plan = await setup(d.finalize, d);
  assert.ok("digest" in plan);
  const grant = { clientId: id(21), consentType: "AllPrincipals", principalId: null, resourceId: id(4), scope: graphScopes.join(" ") };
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
  const d = await provision("m365");
  d.credentials.pop();
  d.principals.pop();
  const plan = await setup(d.finalize, d);
  assert.ok("digest" in plan);
  const send = async (url: string, init: RequestInit) => {
    const response = await d.send(url, init);
    if (init.method === "POST" && url.endsWith("/servicePrincipals")) {
      d.grants.push({ clientId: id(21), consentType: "AllPrincipals", principalId: null, resourceId: id(4), scope: "User.Read" });
    }
    return response;
  };
  await assert.rejects(setup([...d.finalize, "--apply", plan.digest], { ...d, send }), /before write/);
  assert.equal(d.credentials.length, 0);
});

async function existingMail(scopes = readScopes) {
  const d = await provision("m365");
  const app = d.applications[0]!;
  const expanded = app.requiredResourceAccess;
  const grant = { id: "old-grant", clientId: id(21), consentType: "AllPrincipals", principalId: null,
    resourceId: id(4), scope: scopes.join(" ") };
  app.requiredResourceAccess = [{ resourceAppId: graph, resourceAccess: scopes.map(value => ({
    id: d.exposed.find(scope => scope.value === value)!.id, type: "Scope",
  })) }];
  d.grants.push(grant);
  d.writes.length = 0;
  return { ...d, app, expanded, grant, upgrade: [...d.finalize, "--upgrade-from", "mail-read", "--consent", "tenant"] };
}

test("mail-read upgrade changes only the registration and requires separate tenant approval", async () => {
  const d = await existingMail();
  const original = structuredClone(d.grants);
  await assert.rejects(setup(d.finalize, d), /drift/);
  const plan = await setup(d.upgrade, d);
  assert.ok("digest" in plan);
  assert.deepEqual(plan.previous, readScopes);
  assert.deepEqual(plan.additions, graphScopes.filter(scope => !readScopes.includes(scope)));
  assert.deepEqual(plan.resources, [{ appId: graph, scopes: graphScopes }]);
  assert.deepEqual(plan.changes, [{ method: "PATCH", path: "applications/" + id(10), body: { requiredResourceAccess: d.expanded } }]);
  assert.deepEqual(d.writes, []);
  const applied = await setup([...d.upgrade, "--apply", plan.digest], d);
  assert.ok("registered" in applied && applied.consentFingerprint === plan.consentFingerprint);
  assert.deepEqual(d.writes, ["applications/" + id(10)]);
  assert.deepEqual(d.app.requiredResourceAccess, d.expanded);
  assert.deepEqual(d.grants, original);
  const repeated = await setup(d.upgrade, d);
  assert.ok("changes" in repeated && repeated.changes.length === 0);
  await assert.rejects(setup(d.verify, d), /Incomplete tenant consent/);
  d.grant.scope = graphScopes.join(" ");
  assert.ok("verifiedConsent" in await setup(d.verify, d));
  assert.deepEqual(d.writes, ["applications/" + id(10)]);
});

test("upgrade rejects unknown manifests, stale grants, partial consent, missing trust and scope drift", async () => {
  const d = await existingMail();
  await assert.rejects(setup([...d.finalize, "--upgrade-from", "unknown"], d), /pinned M365/);
  await assert.rejects(setup([...d.create, "--upgrade-from", "mail-read"], d), /pinned M365/);
  await assert.rejects(setup([...d.verify, "--upgrade-from", "mail-read"], d), /pinned M365/);
  const plan = await setup(d.upgrade, d);
  assert.ok("digest" in plan);
  const apply = [...d.upgrade, "--apply", plan.digest];
  d.grant.id = "replacement";
  await assert.rejects(setup(apply, d), /digest mismatch/);
  d.grant.scope = "Mail.Read";
  await assert.rejects(setup(apply, d), /Incomplete tenant consent/);
  d.grant.scope = graphScopes.join(" ");
  await assert.rejects(setup(apply, d), /Unexpected delegated scope/);
  d.grants.length = 0;
  await assert.rejects(setup(apply, d), /Missing tenant consent/);
  d.grants.push({ ...d.grant, scope: readScopes.join(" "), id: "old-grant" });
  d.credentials.length = 0;
  await assert.rejects(setup(apply, d), /existing service principal and trust/);
  d.app.requiredResourceAccess = [];
  await assert.rejects(setup(apply, d), /drift/);
  assert.deepEqual(d.writes, []);
});

test("upgrade refuses to report success if the original grant changed during the PATCH", async () => {
  const d = await existingMail();
  const plan = await setup(d.upgrade, d);
  assert.ok("digest" in plan);
  const send = async (url: string, init: RequestInit) => {
    const response = await d.send(url, init);
    if (init.method === "PATCH") d.grant.id = "changed-during-update";
    return response;
  };
  await assert.rejects(setup([...d.upgrade, "--apply", plan.digest], { ...d, send }), /Incomplete readback/);
  assert.deepEqual(d.writes, ["applications/" + id(10)]);
});

function individual(args: string[], catalog = false) {
  assert.equal(args.at(-1), "tenant");
  return [...args.slice(0, -1), catalog ? "individual-catalog" : "individual-read"];
}

const userGrant = { clientId: id(21), resourceId: id(4), scope: readScopes.join(" "), consentType: "Principal", principalId: operator };

test("consent verification and upgrade require explicit reviewed modes", async () => {
  const d = await existingMail();
  for (const args of [d.upgrade, d.verify]) {
    await assert.rejects(setup(args.slice(0, -2), d), /explicit --consent/);
    await assert.rejects(setup([...args.slice(0, -1), "Mail.Read"], d), /explicit --consent/);
  }
  await assert.rejects(setup(individual(d.upgrade, true), d), /explicit --consent/);
  await assert.rejects(setup([...d.finalize, "--consent", "individual-read"], d), /only for verification/);
  assert.deepEqual(d.writes, []);
});

test("individual mail consent accepts only one exact delegated grant for the signed-in member", async () => {
  const d = await provision("m365");
  const verify = individual(d.verify);
  d.writes.length = 0;
  await assert.rejects(setup(verify, d), /Missing individual consent/);
  d.grants.push(userGrant);
  const result = await setup(verify, d);
  assert.ok("verifiedConsent" in result && result.verifiedConsent && result.grantCount === 1);
  assert.equal(result.consentMode, "individual-read");
  assert.deepEqual(result.resources, [{ appId: graph, scopes: readScopes }]);
  await assert.rejects(setup(individual(d.verify, true), d), /Incomplete individual consent/);
  await assert.rejects(setup(d.verify, d), /Missing tenant consent/);
  for (const drift of [{ principalId: id(99) }, { principalId: null, consentType: "AllPrincipals" },
    { resourceId: id(99) }, { clientId: id(99) }, { scope: "User.Read Mail.Read" },
    { scope: userGrant.scope + " Mail.Read" }, { scope: graphScopes.join(" ") }]) {
    d.grants[0] = { ...userGrant, ...drift };
    await assert.rejects(setup(verify, d), /Unexpected|Incomplete/);
  }
  d.grants[0] = userGrant;
  for (const extra of [userGrant, { ...userGrant, principalId: id(99) },
    { ...userGrant, principalId: null, consentType: "AllPrincipals" }]) {
    d.grants.push(extra);
    await assert.rejects(setup(verify, d), /Duplicate|Unexpected/);
    d.grants.pop();
  }
  d.me.id = id(99);
  await assert.rejects(setup(verify, d), /Wrong Azure operator/);
  d.me.id = operator;
  d.me.userType = "Guest";
  await assert.rejects(setup(verify, d), /verified member/);
  d.me.userType = "Member";
  d.roles.push({});
  await assert.rejects(setup(verify, d), /Application permissions/);
  assert.deepEqual(d.writes, []);
});

test("individual Ferry read consent separates Graph identity from the fixture grant", async () => {
  const d = await provision("ferry");
  const verify = individual(d.verify);
  d.writes.length = 0;
  const oidc = readScopes.slice(0, 3);
  d.grants.push({ ...userGrant, scope: oidc.join(" ") });
  await assert.rejects(setup(verify, d), /Missing individual consent/);
  const sample = { ...userGrant, resourceId: id(41), scope: "Fixture.Read" };
  d.grants.push(sample);
  const result = await setup(verify, d);
  assert.deepEqual(result.resources, [{ appId: graph, scopes: oidc }, { appId: id(40), scopes: ["Fixture.Read"] }]);
  d.grants[0] = userGrant;
  await assert.rejects(setup(verify, d), /Unexpected delegated scope/);
  d.grants[0] = { ...userGrant, scope: oidc.join(" ") };
  sample.scope = "Fixture.Read Fixture.Write";
  await assert.rejects(setup(verify, d), /Unexpected delegated scope/);
  assert.ok("verifiedConsent" in await setup(individual(d.verify, true), d));
  assert.deepEqual(d.writes, []);
});

test("an individual mail upgrade preserves the member grant and rejects tenant or mixed approval", async () => {
  const d = await existingMail();
  const args = individual(d.upgrade);
  await assert.rejects(setup(args, d), /Unexpected consent principal/);
  d.grants[0] = userGrant;
  await assert.rejects(setup(d.upgrade, d), /Missing tenant consent/);
  const plan = await setup(args, d);
  assert.ok("digest" in plan);
  const apply = [...args, "--apply", plan.digest];
  d.grants.push(d.grant);
  await assert.rejects(setup(apply, d), /Unexpected consent principal/);
  d.grants.pop();
  await setup(apply, d);
  assert.deepEqual(d.grants, [userGrant]);
  assert.deepEqual(d.writes, ["applications/" + id(10)]);
  assert.ok("verifiedConsent" in await setup(individual(d.verify), d));
  await assert.rejects(setup(individual(d.verify, true), d), /Incomplete individual consent/);
  d.grants[0] = { ...userGrant, scope: graphScopes.join(" ") };
  assert.ok("verifiedConsent" in await setup(individual(d.verify, true), d));
  assert.deepEqual(d.writes, ["applications/" + id(10)]);
});

const admin = ["--prepare-admin-consent", "--manifest", "catalog"];
const tenantGrant = { ...userGrant, consentType: "AllPrincipals", principalId: null };

test("prepare only in private for an exact unapproved app, and read back matching tenant consent", async () => {
  for (const kind of ["m365", "ferry"]) {
    const d = await provision(kind);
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
    await assert.rejects(setup([...d.finalize, "--prepare-admin-consent"], terminal), /manifest/);
    await assert.rejects(setup(d.verify, d), /Missing tenant consent/);
    d.grants.push({ ...tenantGrant, scope: (kind === "ferry" ? graphScopes.slice(0, 3) : graphScopes).join(" ") });
    if (kind === "ferry") {
      await assert.rejects(setup(args, terminal), /Partial tenant consent/);
      d.grants.push({ ...tenantGrant, resourceId: id(41), scope: fixtureScopes.join(" ") });
    }
    const approved = await setup(args, terminal);
    assert.ok("adminConsent" in approved && approved.adminConsent === "already-approved" && approved.verifiedConsent);
    assert.ok(!("adminConsentUrl" in approved));
    assert.ok("verifiedConsent" in await setup([...d.verify, "--manifest", "catalog"], d));
    assert.deepEqual(d.writes, []);
  }
});

test("admin preparation pins the deployed manifest, including the mail-read to catalog transition", async () => {
  const d = await existingMail();
  const terminal = { ...d, interactive: true };
  const startup = [...d.finalize, "--prepare-admin-consent", "--manifest", "mail-read"];
  const expanded = [...d.finalize, ...admin];
  const result = await setup(startup, terminal);
  assert.ok("adminConsent" in result && result.adminConsent === "already-approved" && !("adminConsentUrl" in result));
  assert.ok("verifiedConsent" in await setup([...d.verify, "--manifest", "mail-read"], d));
  await assert.rejects(setup(expanded, terminal), /Registration drift/);
  d.app.requiredResourceAccess = d.expanded;
  await assert.rejects(setup(startup, terminal), /Registration drift/);
  const upgrade = await setup(expanded, terminal);
  assert.ok("adminConsentUrl" in upgrade && upgrade.adminConsent === "upgrade-required" && !upgrade.verifiedConsent);
  d.grant.scope = "Mail.Read";
  await assert.rejects(setup(expanded, terminal), /Incomplete tenant consent/);
  d.grant.scope = "Mail.Read Directory.Read.All";
  await assert.rejects(setup(expanded, terminal), /Unexpected delegated scope/);
  assert.deepEqual(d.writes, []);
});

test("no admin link for wrong tenant, app, fixture, trust, roles or nonfinal registration", async () => {
  const d = await provision("ferry");
  d.writes.length = 0;
  const args = [...d.finalize, ...admin];
  const terminal = { ...d, interactive: true };
  await assert.rejects(setup(args.map(s => s === tenant ? id(80) : s), terminal), /Wrong Azure/);
  await assert.rejects(setup(args.map(s => s === id(11) ? id(81) : s), terminal), /Missing app/);
  await assert.rejects(setup(args.map(s => s === id(40) ? id(82) : s), terminal), /Graph GET failed/);
  await assert.rejects(setup(args.map(s => s === "catalog" ? "mail-read" : s), terminal), /manifest/);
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
  for (const [kind, name, extra] of [
    ["m365", "Productivity Connector (Stage)", []],
    ["ferry", "Sample Workspace (Stage)", ["--backend-app-id", id(40)]],
  ] as const) {
    const args = [...flags, "--kind", kind, "--name", name, "--origin", "https://broker.example.org", ...extra];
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
    d.organizations.pop();
  }
  assert.deepEqual(d.writes, []);
});

test("reveal the pinned directory label only in an explicit private readback after approval", async () => {
  const d = await provision("m365");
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

test("catalog additions preserve prior scopes and stay within Graph limits", () => {
  const additions = Array.from({ length: 30 }, (_, i) => "Sample." + i);
  assert.deepEqual(reviewedAdditions(mailScopes, [...additions, ...mailScopes.toReversed()]), additions);
  assert.throws(() => reviewedAdditions(mailScopes, readScopes), /remove/);
  assert.throws(() => reviewedAdditions(mailScopes, [...mailScopes, "Mail.Read"]), /Duplicate/);
  assert.throws(() => reviewedAdditions([], Array.from({ length: 401 }, (_, i) => "A" + i)), /limits/);
  assert.throws(() => reviewedAdditions([], ["A".repeat(3851)]), /limits/);
});

test("the complete previous mail-only registration can be verified or upgraded from a fixed baseline", async () => {
  const d = await existingMail(mailScopes);
  const manifest = ["--manifest", "mail"];
  const readback = await setup([...d.finalize, "--prepare-admin-consent", ...manifest], d);
  assert.ok("adminConsent" in readback && readback.adminConsent === "already-approved");
  assert.deepEqual(readback.resources, [{ appId: graph, scopes: mailScopes }]);
  assert.ok("verifiedConsent" in await setup([...d.verify, ...manifest], d));
  const args = [...d.finalize, "--upgrade-from", "mail", "--consent", "tenant"];
  const plan = await setup(args, d);
  assert.ok("changes" in plan);
  assert.deepEqual(plan.previous, mailScopes);
  assert.deepEqual(plan.additions, graphScopes.filter(s => !mailScopes.includes(s)));
  assert.deepEqual(plan.resources, [{ appId: graph, scopes: graphScopes }]);
  assert.deepEqual(plan.changes, plan.additions?.length
    ? [{ method: "PATCH", path: "applications/" + id(10), body: { requiredResourceAccess: d.expanded } }] : []);
  await assert.rejects(setup(individual(args), d), /explicit --consent/);
  d.grants[0] = { ...userGrant, scope: mailScopes.join(" ") };
  assert.ok("verifiedConsent" in await setup([...individual(d.verify, true), ...manifest], d));
  assert.ok("changes" in await setup(individual(args, true), d));
  d.exposed[1]!.id = d.exposed[0]!.id;
  await assert.rejects(setup(args, d), /Ambiguous delegated permission/);
  assert.deepEqual(d.writes, []);
});

const stageNames = {
  m365: ["M365 MCP Cloudflare Stage", "Productivity Connector (Stage)"],
  ferry: ["Scope Ferry Cloudflare Stage", "Sample Workspace (Stage)"],
  backend: ["Scope Ferry Fixture Stage", "Sample Workspace API (Stage)"],
} as const;

async function stage(kind: keyof typeof stageNames) {
  const d = kind === "m365" ? await existingMail() : await provision(kind);
  const [name, displayName] = stageNames[kind];
  const app = d.applications[0]!, sp = d.principals[0]!;
  app.displayName = sp.displayName = name;
  if (kind === "ferry") d.grants.push({ ...userGrant, scope: readScopes.slice(0, 3).join(" ") },
    { ...userGrant, resourceId: id(41), scope: "Fixture.Read" });
  const args = [...d.finalize.map(s => s === "Test" ? name : s), "--rename-stage",
    "--application-object-id", id(10), "--principal-object-id", id(21),
    ...(kind === "backend" ? [] : ["--manifest", kind === "m365" ? "mail-read" : "catalog"])];
  d.writes.length = 0;
  return { ...d, app, sp, args, displayName };
}

test("stage names change only on the pinned registration and home service principal", async () => {
  for (const kind of ["m365", "ferry", "backend"] as const) {
    const d = await stage(kind);
    const before = structuredClone({ app: d.app, sp: d.sp, grants: d.grants, credentials: d.credentials });
    const plan = await setup(d.args, d);
    assert.ok("digest" in plan);
    const paths = ["applications/" + id(10), "servicePrincipals/" + id(21)];
    assert.deepEqual(plan.changes, paths.map(path => ({ method: "PATCH", path, body: { displayName: d.displayName } })));
    assert.deepEqual(d.writes, []);
    await setup([...d.args, "--apply", plan.digest], d);
    assert.deepEqual(d.writes, paths);
    const repeated = await setup(d.args, d);
    assert.ok("changes" in repeated && !repeated.changes.length && !("digest" in repeated));
    assert.deepEqual(d.app, { ...before.app, displayName: d.displayName });
    assert.deepEqual(d.sp, { ...before.sp, displayName: d.displayName });
    assert.deepEqual(d.grants, before.grants);
    assert.deepEqual(d.credentials, before.credentials);
  }
});

test("stage rename stops for ID, name, permissions, consent or trust drift", async () => {
  const d = await stage("m365");
  const plan = await setup(d.args, d);
  assert.ok("digest" in plan);
  const apply = [...d.args, "--apply", plan.digest];
  for (const pin of [id(10), id(21), id(11)]) {
    await assert.rejects(setup(apply.map(s => s === pin ? id(88) : s), d), /stage|Missing app/);
  }
  await assert.rejects(setup(d.args.slice(0, -2), d), /manifest/);
  await assert.rejects(setup([...d.args, "--prepare-admin-consent"], d), /legacy stage/);
  await assert.rejects(setup([...d.args, "--upgrade-from", "mail-read"], d), /legacy stage/);
  await assert.rejects(setup(d.args.map(s => s === "mail-read" ? "catalog" : s), d), /drift/);
  d.grants[0]!.id = "replacement";
  await assert.rejects(setup(apply, d), /digest mismatch/);
  d.grants.push({ ...userGrant, principalId: id(88) });
  await assert.rejects(setup(d.args, d), /stage member/);
  d.grants.pop();
  d.credentials.length = 0;
  await assert.rejects(setup(d.args, d), /trust/);
  d.sp.displayName = "Unrelated";
  await assert.rejects(setup(d.args, d), /stage service principal/);
  d.app.displayName = "Unrelated";
  await assert.rejects(setup(d.args, d), /stage registration/);
  await assert.rejects(setup(d.args.map(s => s === stageNames.m365[0] ? "Unrelated" : s), d), /legacy stage/);
  assert.deepEqual(d.writes, []);

  const ferry = await stage("ferry");
  ferry.grants.push({ ...tenantGrant, scope: readScopes.slice(0, 3).join(" ") });
  await assert.rejects(setup(ferry.args, ferry), /Partial tenant consent/);
  assert.deepEqual(ferry.writes, []);
});

test("stage rename rechecks grants between writes and accepts automatic name synchronization", async () => {
  for (const sync of [true, false]) {
    const d = await stage("ferry");
    const plan = await setup(d.args, d);
    assert.ok("digest" in plan);
    const send = async (url: string, init: RequestInit) => {
      const response = await d.send(url, init);
      if (init.method === "PATCH") {
        if (sync) d.sp.displayName = d.app.displayName;
        else d.grants[0]!.id = "replacement";
      }
      return response;
    };
    const apply = setup([...d.args, "--apply", plan.digest], { ...d, send });
    if (sync) await apply;
    else await assert.rejects(apply, /before write/);
    assert.deepEqual(d.writes, ["applications/" + id(10)]);
    const pending = await setup(d.args, d);
    assert.ok("changes" in pending && pending.changes.length === (sync ? 0 : 1));
  }
});
