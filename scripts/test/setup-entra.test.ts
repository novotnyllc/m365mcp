import { existsSync, mkdtempSync, readFileSync, statSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { pathToFileURL } from "node:url";
import { afterAll, beforeEach, onTestFinished, afterEach, expect, test, vi } from "vitest";
import { run } from "../setup-entra.ts";

const files = vi.hoisted(() => ({ sandbox: "", failWrite: false }));
vi.mock("node:fs", async importOriginal => {
  const fs = await importOriginal<typeof import("node:fs")>();
  // Never write to the real lock, even if a negative approval test regresses.
  function redirect(path: Parameters<typeof fs.writeFileSync>[0]) {
    if (path instanceof URL && path.pathname.includes("/infra/m365-scopes.lock.json")) {
      if (!files.sandbox) throw Error("Lock sandbox not set");
      return new URL(path.pathname.split("/").at(-1)!, files.sandbox);
    }
    return path;
  }
  return { ...fs,
    writeFileSync: (path: URL, data: string, opt: object) => {
      if (files.failWrite && typeof path === "number") throw Error("No space");
      fs.writeFileSync(redirect(path), data, opt);
    },
    renameSync: (from: URL, to: URL) => fs.renameSync(redirect(from) as URL, redirect(to) as URL),
  };
});
const lock = readFileSync(new URL("../../infra/m365-scopes.lock.json", import.meta.url), "utf8");
const scopes: string[] = JSON.parse(lock);
const temp = mkdtempSync(join(tmpdir(), "entra-"));
afterAll(() => rmSync(temp, { recursive: true }));
files.sandbox = pathToFileURL(temp + "/").href;
const full = join(temp, "full.json");
const read = join(temp, "read.json");
const pair = ["--full-permissions", full, "--read-permissions", read];
const report = (permissions: string[], readOnly: boolean) => ({
  mode: "org", readOnly, permissions, toolPermissions: permissions, effectivePermissions: permissions,
  disabledTools: [], missingAllowedScopesForTools: [], extraAllowedScopesNotUsedByTools: [],
});
const log = vi.spyOn(console, "log").mockImplementation(() => {});
const output = () => log.mock.calls.flat().join("\n");
afterEach(() => {
  vi.clearAllMocks();
  vi.unstubAllGlobals();
});

test("pinned Full + Read-Only union and offline diff", async () => {
  expect(scopes).toEqual([...new Set(scopes)].sort());
  writeFileSync(full, JSON.stringify(report(scopes.slice(1), false)));
  writeFileSync(read, JSON.stringify(report([scopes[0]!], true)));
  await run(["--check-scopes", ...pair]);
  writeFileSync(read, JSON.stringify(report(["RoleManagement.Read.All", "Directory.ReadWrite.All", "User.ReadWrite.All"], true)));
  await expect(run(["--check-scopes", ...pair])).rejects.toThrow(/drift/);
  expect(output()).toContain("- " + scopes[0]);
  for (const scope of ["RoleManagement.Read.All", "Directory.ReadWrite.All", "User.ReadWrite.All"]) {
    expect(output()).toContain("+ " + scope + " [privileged]");
  }
});

test("refuses missing, swapped or non-delegated reports", async () => {
  await expect(run(["--check-scopes", ...pair.slice(0, 2)])).rejects.toThrow();
  writeFileSync(full, JSON.stringify(report(scopes, false)));
  writeFileSync(read, JSON.stringify(report(scopes, false)));
  await expect(run(["--check-scopes", ...pair])).rejects.toThrow();
  writeFileSync(read, JSON.stringify({ ...report(scopes, true), applicationPermissions: ["Mail.Read"] }));
  await expect(run(["--check-scopes", ...pair])).rejects.toThrow();
});

const tenant = "11111111-1111-1111-1111-111111111111";
const client = "22222222-2222-2222-2222-222222222222";
const sp = "33333333-3333-3333-3333-333333333333";
const uami = "44444444-4444-4444-4444-444444444444";
const resource = "55555555-5555-5555-5555-555555555555";
const partner = "66666666-6666-6666-6666-666666666666";
const oid = "77777777-7777-7777-7777-777777777777";
const graph = "00000003-0000-0000-c000-000000000000";
const callback = "https://mcp.example.org/callback";
const common = ["--tenant-id", tenant];
const bootstrap = [...common, "--phase", "bootstrap", "--display-name", "Example"];
const target = [...common, "--client-id", client, "--callback-url", callback];
const fic = ["--uami-principal-id", uami];
const finalize = [...target, "--phase", "finalize", ...fic];
const verify = [...target, "--verify", ...fic];
const flag = "--approve-scope-additions";
const permissions = scopes.map((value, index) => ({
  value, id: "00000000-2222-3333-4444-" + String(index).padStart(12, "0"), isEnabled: true,
}));
const { cmd, question } = vi.hoisted(() => ({ cmd: vi.fn(), question: vi.fn() }));
vi.mock("node:child_process", () => ({ execFileSync: cmd }));
vi.mock("node:readline/promises", () => ({ createInterface: () => ({ question, close: vi.fn() }) }));

// Simulate the process boundary, including readback after writes. Never invoke Azure.
function setup() {
  const state = {
    app: {} as Record<string, unknown>,
    principal: {} as Record<string, unknown>,
    grants: [] as Record<string, unknown>[],
    credentials: [] as Record<string, unknown>[],
    writes: [] as string[], patches: [] as object[], badPath: "", rbac: false, available: permissions, tokenFailure: false,
  };
  const account = { id: oid, tenantId: tenant, environmentName: "AzureCloud" };
  function respond(args: string[]) {
    const arg = (key: string) => args[args.indexOf(key) + 1]!;
    if (args[0] === "account") {
      if (args[1] === "show") return account;
      if (args[1] === "list") return [account];
      if (args[1] === "get-access-token") {
        if (state.tokenFailure) throw Error("token-canary");
        return { tenant: arg("--tenant"), accessToken: "token-canary" };
      }
    }
    if (args[0] === "identity") return [{ principalId: uami, tenantId: tenant }];
    if (args[0] === "role") return state.rbac ? [{}] : [];
    if (args[0] !== "rest") throw Error("Unexpected CLI call");
    const path = new URL(arg("--url")).pathname.replace(/^\/v1.0/, "");
    const method = arg("--method");
    const body = args.includes("--body") ? JSON.parse(arg("--body")) : {};
    const list = (value: unknown[]) => ({ value });
    if (method !== "GET") state.writes.push(method + " " + path);
    if (method === "PATCH") state.patches.push(body);
    if (method === "POST" && path === "/applications") {
      state.app = { id: client, appId: client, appRoles: [], keyCredentials: [], passwordCredentials: [], ...body };
      return state.app;
    }
    if (method === "POST" && path === "/servicePrincipals") {
      state.principal = { id: sp, appOwnerOrganizationId: tenant, servicePrincipalType: "Application",
        accountEnabled: true, appRoles: [], keyCredentials: [], passwordCredentials: [], ...body };
      return state.principal;
    }
    if (method === "PATCH" && path === "/applications/" + client) return Object.assign(state.app, body);
    if (method === "POST" && path.endsWith("/federatedIdentityCredentials")) return state.credentials.push(body);
    if (method === "POST" && path === "/oauth2PermissionGrants") return state.grants.push({ id: "consent", ...body });
    if (method === "PATCH" && path === "/oauth2PermissionGrants/consent") return Object.assign(state.grants[0]!, body);
    if (method !== "GET") throw Error("Unexpected mutation");
    if (path.startsWith("/servicePrincipals(appId=")) return { id: resource, appId: graph, oauth2PermissionScopes: state.available };
    if (path === "/me") return { id: oid };
    if (path === "/applications") return list(state.app.id ? [state.app] : []);
    if (path === "/servicePrincipals") return list(state.principal.id ? [state.principal] : []);
    if (path.endsWith("/federatedIdentityCredentials")) return list(state.credentials);
    if (path.endsWith("/oauth2PermissionGrants")) return list(state.grants);
    if (state.badPath && path.endsWith(state.badPath)) return list([{ id: partner }]);
    if (/\/(owners|appRoleAssignments|transitiveMemberOf|roleAssignments)$/.test(path)) return list([]);
    throw Error("Unexpected Graph path");
  }
  cmd.mockImplementation((_: string, args: string[]) => JSON.stringify(respond(args)));
  question.mockResolvedValue("APPROVE");
  return state;
}

beforeEach(() => {
  for (const stream of [process.stdin, process.stdout]) {
    const old = Object.getOwnPropertyDescriptor(stream, "isTTY");
    Object.defineProperty(stream, "isTTY", { value: true, configurable: true });
    onTestFinished(() => {
      if (old) Object.defineProperty(stream, "isTTY", old);
      else Reflect.deleteProperty(stream, "isTTY");
    });
  }
});

test("no registration, permission, grant or lock mutation without explicit TTY approval", async () => {
  const state = setup();
  writeFileSync(full, JSON.stringify(report(scopes.slice(1), false)));
  writeFileSync(read, JSON.stringify(report([scopes[1]!], true)));
  await expect(run([...bootstrap, ...pair])).rejects.toThrow(/interactive/);
  question.mockResolvedValueOnce("no");
  await expect(run([...bootstrap, ...pair, flag])).rejects.toThrow(/declined/);
  Object.defineProperty(process.stdin, "isTTY", { value: false, configurable: true });
  await expect(run([...bootstrap, flag])).rejects.toThrow(/interactive/);
  expect(state.writes).toEqual([]);
  expect(readFileSync(new URL("../../infra/m365-scopes.lock.json", import.meta.url), "utf8")).toBe(lock);
});

test("checks live delegated catalog and tenant before writing", async () => {
  const state = setup();
  state.available = permissions.slice(1);
  await expect(run([...bootstrap, flag])).rejects.toThrow(/delegated scope/);
  await expect(run([...bootstrap.slice(2), "--tenant-id", partner, flag])).rejects.toThrow(/tenant/);
  expect(question).not.toHaveBeenCalled();
  expect(state.writes).toEqual([]);
});

test("two-phase creation, home consent, exact FIC, hardening and idempotent verification", async () => {
  const state = setup();
  await run([...bootstrap, flag]);
  expect(state.app).toMatchObject({
    signInAudience: "AzureADMultipleOrgs", isFallbackPublicClient: false,
    servicePrincipalLockConfiguration: { isEnabled: true, allProperties: true },
    optionalClaims: { idToken: [{ name: "acct", essential: false }, { name: "auth_time", essential: false }] },
    requiredResourceAccess: [{ resourceAppId: graph, resourceAccess: permissions.map(p => ({ id: p.id, type: "Scope" })) }],
    web: { redirectUris: [], implicitGrantSettings: { enableIdTokenIssuance: false, enableAccessTokenIssuance: false } },
  });
  expect(state.grants).toEqual([{ id: "consent", clientId: sp, consentType: "AllPrincipals",
    resourceId: resource, scope: scopes.join(" ") }]);
  expect(output()).toContain("ENTRA_CLIENT_ID=" + client);
  state.writes.length = 0;
  await run(bootstrap);
  await expect(run(verify)).rejects.toThrow();
  expect(state.writes).toEqual([]);
  state.app.spa = { redirectUris: ["https://bad.test"] };
  state.app.publicClient = { redirectUris: ["myapp://test"] };
  await run(finalize);
  expect(state.patches[0]).not.toHaveProperty("requiredResourceAccess");
  expect(state.app).toMatchObject({ web: { redirectUris: [callback] },
    publicClient: { redirectUris: [] }, spa: { redirectUris: [] } });
  expect(state.credentials).toEqual([{ issuer: "https://login.microsoftonline.com/" + tenant + "/v2.0",
    audiences: ["api://AzureADTokenExchange"], subject: uami, name: "m365mcp-uami" }]);
  expect(output()).toContain("/organizations/v2.0/adminconsent?");
  expect(output()).toContain("state=");
  state.writes.length = 0;
  await run(finalize);
  await run(verify);
  await run(bootstrap);
  expect(state.writes).toEqual([]);
  expect(question).toHaveBeenCalledTimes(1);
});

test("finalize upgrades an acct-only registration without changing Graph consent or credentials", async () => {
  const state = setup();
  await run([...bootstrap, flag]);
  await run(finalize);
  state.writes.length = 0;
  state.patches.length = 0;
  state.app.optionalClaims = { idToken: [{ name: "acct", essential: false }] };
  await expect(run(verify)).rejects.toThrow(/auth_time claim/);
  expect(state.writes).toEqual([]);
  await run(finalize);
  await run(verify);
  await run(finalize);
  expect(state.writes).toEqual(["PATCH /applications/" + client]);
  expect(state.patches[0]).not.toHaveProperty("requiredResourceAccess");
  expect(state.app.optionalClaims).toEqual({
    idToken: [{ name: "acct", essential: false }, { name: "auth_time", essential: false }],
  });
});

test("claim-only upgrades preserve unrelated claims and application settings", async () => {
  const state = setup();
  await run([...bootstrap, flag]);
  await run(finalize);
  const groups = { name: "groups", essential: false, source: null, additionalProperties: ["sam_account_name"] };
  const existing = {
    idToken: [groups, { name: "acct", essential: false }],
    saml2Token: [groups], accessToken: [{ name: "email", essential: true, source: null }],
    kerberosTicket: [{ ...groups, additionalProperties: ["cloud_only_group_sids"] }],
  };
  state.app.optionalClaims = existing;
  Object.assign(state.app.web as object, { logoutUrl: "https://mcp.example.org/signout" });
  state.patches.length = 0;
  await run(finalize);
  await run(verify);
  await run(finalize);
  expect(state.patches).toEqual([{ optionalClaims: {
    ...existing, idToken: [...existing.idToken, { name: "auth_time", essential: false }],
  } }]);
  expect(state.app.web).toHaveProperty("logoutUrl", "https://mcp.example.org/signout");
  state.app.optionalClaims = { ...existing, futureToken: [] };
  await expect(run(finalize)).rejects.toThrow();
  expect(state.patches).toHaveLength(1);
});

test("approved report update converges in the registration, admin consent and lock", async () => {
  const state = setup();
  await run([...bootstrap, flag]);
  await run(finalize);
  state.grants.push({ id: "user", resourceId: resource, clientId: sp,
    consentType: "Principal", scope: "openid profile email offline_access" });
  await run(verify);
  const extra = "RoleManagement.Read.Directory";
  state.available = [...permissions, { id: partner, value: extra, isEnabled: true }];
  writeFileSync(full, JSON.stringify(report(scopes.slice(1), false)));
  writeFileSync(read, JSON.stringify(report([extra], true)));
  state.writes.length = 0;
  await expect(run([...verify, ...pair, flag])).rejects.toThrow(/drift/);
  await expect(run([...finalize, ...pair])).rejects.toThrow(/interactive/);
  expect(state.writes).toEqual([]);
  await run([...finalize, ...pair, flag]);
  const expected = [...scopes.slice(1), extra].sort();
  expect(state.grants[0]!.scope).toBe(expected.join(" "));
  expect(JSON.parse(readFileSync(join(temp, "m365-scopes.lock.json"), "utf8"))).toEqual(expected);
  expect(state.patches.at(-2)).toMatchObject({ requiredResourceAccess: [{ resourceAppId: graph,
    resourceAccess: expected.map(value => ({ type: "Scope", id: state.available.find(p => p.value === value)!.id })) }] });
});

type State = ReturnType<typeof setup>;
const drift: [string, (s: State) => void][] = [
  ["acct", s => s.app.optionalClaims = null],
  ["custom auth_time", s => s.app.optionalClaims = { idToken: [
    { name: "acct", essential: false }, { name: "auth_time", essential: false, source: "user" },
  ] }],
  ["public client", s => s.app.isFallbackPublicClient = true],
  ["implicit grant", s => s.app.web = { redirectUris: [callback],
    implicitGrantSettings: { enableIdTokenIssuance: true, enableAccessTokenIssuance: false } }],
  ["lock", s => s.app.servicePrincipalLockConfiguration = null],
  ["extra redirect", s => s.app.spa = { redirectUris: ["https://bad.test"] }],
  ["second FIC", s => s.credentials.push(s.credentials[0]!)],
  ["wrong FIC subject", s => s.credentials[0]!.subject = partner],
  ["wrong FIC name", s => s.credentials[0]!.name = "other-uami"],
  ["second password", s => s.app.passwordCredentials = [{ keyId: oid, startDateTime: "2001", endDateTime: "2035" }]],
  ["certificate", s => s.app.keyCredentials = [{}]],
  ["app role", s => s.app.appRoles = [{}]],
  ["application permission", s => s.app.requiredResourceAccess = [{ resourceAppId: graph,
    resourceAccess: [{ id: permissions[0]!.id, type: "Role" }] }]],
  ["sp credentials", s => s.principal.passwordCredentials = [{}]],
  ["owners", s => s.badPath = "/owners"],
  ["app permission grant", s => s.badPath = "/appRoleAssignments"],
  ["directory role", s => s.badPath = "/transitiveMemberOf"],
  ["scoped directory role", s => s.badPath = "/roleAssignments"],
  ["ARM", s => s.rbac = true],
  ["consent", s => s.grants[0]!.scope = "User.Read"],
  ["per-user grant", s => s.grants.push({ ...s.grants[0], consentType: "Principal", scope: "Extra.Scope" })],
];
test.each(drift)("verify refuses %s without mutating", async (_, change) => {
  const state = setup();
  await run([...bootstrap, flag]);
  await run(finalize);
  state.writes.length = 0;
  change(state);
  await expect(run(verify)).rejects.toThrow();
  expect(state.writes).toEqual([]);
});

const issue = (file: string) => [...target, "--phase", "finalize", "--auth-mode", "secret", "--secret-file", file];

test("secret mode issues once to private, exclusive files with an explicit expiry and does not log it", async () => {
  const state = setup();
  await run([...bootstrap, flag]);
  const file = join(temp, "secret");
  const args = issue(file);
  const pin = file + ".key-id";
  const start = Date.now();
  const lifetime = 180 * 24 * 60 * 60 * 1000;
  vi.stubGlobal("fetch", vi.fn((url: string, init: RequestInit) => {
    expect(url).toBe("https://graph.microsoft.com/v1.0/applications/" + client + "/addPassword");
    expect(init.method).toBe("POST");
    for (const path of [file, pin]) {
      expect(statSync(path).mode & 0o777).toBe(0o600);
      expect(statSync(path).size).toBe(0);
    }
    const { endDateTime } = JSON.parse(String(init.body)).passwordCredential;
    expect(Date.parse(endDateTime)).toBeGreaterThanOrEqual(start + lifetime);
    expect(Date.parse(endDateTime)).toBeLessThanOrEqual(Date.now() + lifetime);
    state.app.passwordCredentials = [{ keyId: oid, startDateTime: "2000", endDateTime }];
    return Response.json({ keyId: oid, secretText: "secret-canary" });
  }));
  writeFileSync(file, "existing");
  await expect(run(args)).rejects.toThrow();
  expect(readFileSync(file, "utf8")).toBe("existing");
  rmSync(file);
  writeFileSync(pin, "existing pin");
  await expect(run(args)).rejects.toThrow();
  expect(readFileSync(pin, "utf8")).toBe("existing pin");
  expect(existsSync(file)).toBe(false);
  rmSync(pin);
  state.tokenFailure = true;
  await expect(run(args)).rejects.toThrow(/token/i);
  expect(existsSync(file)).toBe(false);
  expect(existsSync(pin)).toBe(false);
  expect(fetch).not.toHaveBeenCalled();
  state.tokenFailure = false;
  await run(args);
  await run(args);
  const reuse = [...target, "--verify", "--auth-mode", "secret"];
  expect(readFileSync(pin, "utf8").trim()).toBe(oid);
  await expect(run(reuse)).rejects.toThrow(/key ID/);
  await run([...reuse, "--secret-key-id-file", pin]);
  state.app.optionalClaims = { idToken: [{ name: "acct", essential: false }] };
  state.writes.length = 0;
  await run([...target, "--phase", "finalize", "--auth-mode", "secret", "--secret-key-id-file", pin]);
  await run([...reuse, "--secret-key-id-file", pin]);
  expect(state.writes).toEqual(["PATCH /applications/" + client]);
  state.app.passwordCredentials = [{ keyId: oid, startDateTime: "2000", endDateTime: "2001" }];
  await expect(run([...reuse, "--secret-key-id-file", pin])).rejects.toThrow(/inactive/);
  state.app.passwordCredentials = [{ keyId: partner, startDateTime: "2000", endDateTime: "2100" }];
  await expect(run([...reuse, "--secret-key-id-file", pin])).rejects.toThrow(/key ID/);
  await expect(run(args)).rejects.toThrow(/key ID/);
  expect(fetch).toHaveBeenCalledTimes(1);
  expect(readFileSync(file, "utf8")).toBe("secret-canary");
  expect(output()).not.toContain("canary");
});

test("a rejected password request releases only unchanged empty files created for this attempt", async () => {
  setup();
  await run([...bootstrap, flag]);
  const file = join(temp, "rejected");
  const pin = file + ".key-id";
  vi.stubGlobal("fetch", vi.fn(() => new Response("sensitive-canary", { status: 403 })));
  await expect(run(issue(file))).rejects.toThrow(/HTTP 403/);
  expect(existsSync(file)).toBe(false);
  expect(existsSync(pin)).toBe(false);
  vi.stubGlobal("fetch", vi.fn(() => {
    rmSync(file);
    writeFileSync(file, "");
    writeFileSync(pin, "changed");
    return new Response("sensitive-canary", { status: 400 });
  }));
  await expect(run(issue(file))).rejects.toThrow(/HTTP 400/);
  expect(readFileSync(file, "utf8")).toBe("");
  expect(readFileSync(pin, "utf8")).toBe("changed");
  expect(output()).not.toContain("canary");
});

test.each(["timeout", "server error", "malformed success"])("a %s keeps both files to block duplicate issuance", async failure => {
  setup();
  await run([...bootstrap, flag]);
  const file = join(temp, failure);
  vi.stubGlobal("fetch", vi.fn(() => {
    if (failure === "timeout") throw new Error("timeout-canary");
    if (failure === "server error") return new Response("error-canary", { status: 503 });
    return Response.json({ secretText: "secret-canary" });
  }));
  await expect(run(issue(file))).rejects.toThrow(/inspect/i);
  expect(statSync(file).size).toBe(0);
  expect(statSync(file + ".key-id").size).toBe(0);
  // Even if Graph still shows no password, the same paths must block another POST.
  await expect(run(issue(file))).rejects.toThrow();
  expect(fetch).toHaveBeenCalledTimes(1);
  expect(output()).not.toContain("canary");
});

test("a failed secret write leaves no usable key ID, and a retry does not trust the orphan", async () => {
  const state = setup();
  await run([...bootstrap, flag]);
  const file = join(temp, "failed-secret");
  const args = issue(file);
  vi.stubGlobal("fetch", vi.fn(() => {
    state.app.passwordCredentials = [{ keyId: oid, startDateTime: "2000", endDateTime: "2100" }];
    return Response.json({ keyId: oid, secretText: "secret-canary" });
  }));
  files.failWrite = true;
  try {
    await expect(run(args)).rejects.toThrow(/inspect/i);
  } finally {
    files.failWrite = false;
  }
  expect(statSync(file).size).toBe(0);
  expect(statSync(file + ".key-id").size).toBe(0);
  await expect(run(args)).rejects.toThrow(/key ID/);
  expect(fetch).toHaveBeenCalledTimes(1);
  expect(output()).not.toContain("canary");
});

test("UPNs resolve in the approved tenant without granting a whole subject domain", async () => {
  setup();
  const args = [...bootstrap, "--allowed-tenants", "example.org", "--subject-domains", "partner.test", "--upns"];
  vi.stubGlobal("fetch", vi.fn((url: string) => {
    if (url.startsWith("https://login.microsoftonline.com/")) {
      return Response.json({ issuer: "https://login.microsoftonline.com/" +
        (url.includes("example.org") ? tenant : partner) + "/v2.0" });
    }
    return Response.json({ id: oid, userType: "Member",
      userPrincipalName: url.includes("example.org") ? "a@example.org" : "b@partner.test" });
  }));
  await expect(run([...args, "x@bad.test"])).rejects.toThrow(/approved domain/);
  await run([...args, "a@example.org,b@partner.test", flag]);
  expect(output()).toContain("ALLOWED_TENANTS=example.org\n");
  expect(output()).toContain("ALLOWED_SUBJECTS=" + tenant + "/" + oid + "," + partner + "/" + oid);
  expect(output()).toContain("partner.test/" + oid);
  expect(output()).not.toContain("b@");
  expect(cmd).toHaveBeenCalledWith("az", expect.arrayContaining(["get-access-token", partner]), expect.anything());
});

test.each(["http://example.org/callback", callback + "?q", callback + "#", callback + "/../callback",
  "https://bad@example.org/callback"])("reject unsafe callback %s", async url => {
  await expect(run(verify.map(value => value === callback ? url : value))).rejects.toThrow(/callback/);
  expect(cmd).not.toHaveBeenCalled();
});
