import { randomBytes } from "node:crypto";
import { closeSync, fstatSync, fsyncSync, lstatSync, openSync, readFileSync, renameSync, unlinkSync, writeFileSync } from "node:fs";
import { isAbsolute } from "node:path";
import { createInterface } from "node:readline/promises";
import { parseArgs } from "node:util";
import { z } from "zod";
import { guid, tenantId } from "../sidecar/src/config.ts";
import { addPassword, authority, directory, graphId, issuer, RequestRejected, requireCondition, resolvePolicy, SetupError,
  type Application } from "./entra-graph.ts";

const lock = new URL("../infra/m365-scopes.lock.json", import.meta.url);
const scopeList = z.array(z.string().regex(/^[A-Za-z][A-Za-z0-9]*(?:\.[A-Za-z0-9]+)+$/))
  .min(1).refine(a => new Set(a).size === a.length);
const empty = z.array(z.never());
const equal = (a: string[], b: string[]) => a.toSorted().join(" ") === b.toSorted().join(" ");

function report(file: string, readOnly: boolean) {
  const data = z.strictObject({
    mode: z.literal("org"), readOnly: z.literal(readOnly),
    permissions: scopeList, toolPermissions: scopeList, effectivePermissions: scopeList,
    disabledTools: empty, missingAllowedScopesForTools: empty, extraAllowedScopesNotUsedByTools: empty,
  }).parse(JSON.parse(readFileSync(file, "utf8")));
  requireCondition(equal(data.permissions, data.toolPermissions) && equal(data.permissions, data.effectivePermissions),
    "Inconsistent --list-permissions report");
  return data.permissions;
}

function diff(label: string, current: string[], desired: string[]) {
  if (equal(current, desired)) return false;
  console.log(label);
  for (const [prefix, names, exclude] of [["-", current, desired], ["+", desired, current]] as const) {
    for (const name of names.filter(x => !exclude.includes(x)).sort()) {
      const privileged = /^(Directory\.|RoleManagement\.|User\.ReadWrite)/i.test(name);
      console.log(prefix + " " + name + (privileged ? " [privileged]" : ""));
    }
  }
  return true;
}

async function confirm(enabled: boolean) {
  requireCondition(enabled && process.stdin.isTTY && process.stdout.isTTY,
    "Scope changes require --approve-scope-additions and an interactive terminal");
  const rl = createInterface({ input: process.stdin, output: process.stdout });
  try {
    const answer = await rl.question("Apply exactly these delegated Graph changes and home admin consent? Type APPROVE: ");
    requireCondition(answer === "APPROVE", "Scope changes declined");
  } finally {
    rl.close();
  }
}

const string = { type: "string" } as const;
const boolean = { type: "boolean" } as const;
function options(args: string[]) {
  const { values: v, tokens } = parseArgs({ args, tokens: true, options: {
    phase: string, verify: boolean, "check-scopes": boolean, "tenant-id": string, "client-id": string,
    "display-name": string, "full-permissions": string, "read-permissions": string,
    "approve-scope-additions": boolean, "auth-mode": string, "secret-file": string, "secret-key-id-file": string,
    "callback-url": string, "uami-principal-id": string, "allowed-tenants": string,
    "subject-domains": string, upns: string,
  } });
  requireCondition(tokens.length === Object.keys(v).length, "Duplicate or invalid options");
  requireCondition([v.phase, v.verify, v["check-scopes"]].filter(Boolean).length === 1,
    "Select --phase bootstrap, --phase finalize, --verify or --check-scopes");
  const full = v["full-permissions"], read = v["read-permissions"];
  requireCondition((full && read) || (full === undefined && read === undefined && !v["check-scopes"]),
    "Supply both --full-permissions and --read-permissions");
  const current = scopeList.parse(JSON.parse(readFileSync(lock, "utf8")));
  requireCondition(current.join(" ") === current.toSorted().join(" "), "Scope lock must be sorted");
  const desired = full && read ? [...new Set([...report(full, false), ...report(read, true)])].sort() : current;
  const changed = diff("Scope lock", current, desired);
  if (v["check-scopes"]) {
    requireCondition(!changed, "Upstream scope drift");
    console.log("Both org reports match the lock (" + current.length + " scopes)");
    return;
  }

  const phase = v.verify ? "verify" : z.enum(["bootstrap", "finalize"]).parse(v.phase);
  const bootstrap = phase === "bootstrap";
  const tid = tenantId.parse(v["tenant-id"]);
  const client = guid.optional().parse(v["client-id"]);
  const name = v["display-name"];
  requireCondition(bootstrap && !client ? name && /^[a-zA-Z0-9][a-zA-Z0-9 ._-]{0,119}$/.test(name) : client && !name,
    "Use --display-name for initial bootstrap or --client-id to target an existing registration");
  const callback = v["callback-url"];
  const url = callback && URL.parse(callback);
  requireCondition(bootstrap ? callback === undefined : url && url.protocol === "https:" && callback === url.origin + "/callback",
    "Finalize and verify require a canonical HTTPS --callback-url ending in /callback");
  const mode = z.enum(["fic", "secret"]).default("fic").parse(v["auth-mode"]);
  const uami = guid.optional().parse(v["uami-principal-id"]);
  const file = v["secret-file"];
  requireCondition(bootstrap || mode === "secret" ? !uami : uami, "Use --uami-principal-id only with FIC finalize or verify");
  requireCondition(file === undefined || phase === "finalize" && mode === "secret" && isAbsolute(file),
    "Only use --secret-file with secret finalize and an absolute path");
  const pin = v["secret-key-id-file"];
  requireCondition(pin === undefined || mode === "secret" && !file && isAbsolute(pin),
    "Use a separate absolute --secret-key-id-file for verification or reuse");
  const keyIdFile = file ? file + ".key-id" : pin;
  const csv = (s?: string) => s === undefined ? [] : s.toLowerCase().split(",").map(x => x.trim());
  return { phase, tid, client, name, callback, mode, uami, file, keyIdFile, desired, changed,
    approve: !!v["approve-scope-additions"], tenants: csv(v["allowed-tenants"]),
    subjects: csv(v["subject-domains"]), upns: csv(v.upns) };
}
type Settings = NonNullable<ReturnType<typeof options>>;
type Registration = NonNullable<ReturnType<ReturnType<typeof directory>["findApp"]>>;

const idClaims = ["acct", "auth_time"];
const hardening = {
  signInAudience: "AzureADMultipleOrgs", isFallbackPublicClient: false,
  servicePrincipalLockConfiguration: { isEnabled: true, allProperties: true },
  publicClient: { redirectUris: [] }, spa: { redirectUris: [] },
};
const platform = (uris: string[]) => ({ redirectUris: uris,
  implicitGrantSettings: { enableAccessTokenIssuance: false, enableIdTokenIssuance: false } });
function managedClaims(existing?: Application["optionalClaims"]) {
  const other = existing?.idToken.filter(c => !idClaims.includes(c.name)) ?? [];
  return { ...existing, idToken: [...other, ...idClaims.map(name => ({ name, essential: false }))] };
}
function drift(app: Application, callback?: string) {
  const issues = [];
  if (app.signInAudience !== hardening.signInAudience) issues.push("audience");
  if (app.isFallbackPublicClient !== false || app.publicClient.redirectUris.length) issues.push("public client");
  const implicit = app.web.implicitGrantSettings;
  if (implicit.enableAccessTokenIssuance || implicit.enableIdTokenIssuance) issues.push("implicit grant");
  const config = app.servicePrincipalLockConfiguration;
  if (!config?.isEnabled || !config.allProperties) issues.push("property lock");
  for (const name of idClaims) {
    const matches = app.optionalClaims?.idToken.filter(c => c.name === name) ?? [];
    if (matches.length !== 1 || matches[0]!.essential || matches[0]!.source || matches[0]!.additionalProperties?.length)
      issues.push(name + " claim");
  }
  if (app.spa.redirectUris.length || !equal(app.web.redirectUris, callback ? [callback] : [])) issues.push("redirect URIs");
  return issues;
}
const ficName = "m365mcp-uami";
function checkCredential({ app, credential }: Registration, o: Settings) {
  const password = app.passwordCredentials[0];
  if (password) {
    requireCondition(o.mode === "secret" && Date.parse(password.startDateTime) <= Date.now() &&
      Date.parse(password.endDateTime) > Date.now(), "Unexpected or inactive client secret");
    requireCondition(o.keyIdFile, "Missing key ID. Supply --secret-key-id-file from issuance");
    const saved = readFileSync(o.keyIdFile, "utf8").trim();
    requireCondition(saved === password.keyId, "Unexpected client secret key ID. Check for replacement or partial issuance");
  }
  if (credential) {
    requireCondition(o.mode === "fic" && credential.name === ficName && credential.issuer === issuer(o.tid) &&
      credential.audiences[0] === "api://AzureADTokenExchange" &&
      guid.safeParse(credential.subject).success && (!o.uami || credential.subject === o.uami),
    "Unexpected federated credential");
  }
  return !!(password || credential);
}

function closeOutput(fd: number, path: string, discard: boolean) {
  try {
    if (!discard) return;
    // Check the name against the still-open descriptor in the operator's private directory.
    const opened = fstatSync(fd, { bigint: true });
    const entry = lstatSync(path, { bigint: true, throwIfNoEntry: false });
    if (entry?.isFile() && entry.size === 0n && entry.nlink === 1n && opened.ino !== 0n &&
        entry.dev === opened.dev && entry.ino === opened.ino) unlinkSync(path);
  } finally {
    closeSync(fd);
  }
}

async function issuePassword(o: Settings, path: string) {
  requireCondition(o.file && o.keyIdFile, "Supply --secret-file for initial secret issuance");
  const fd = openSync(o.file, "wx", 0o600);
  let mayHaveIssued = false;
  try {
    const pin = openSync(o.keyIdFile, "wx", 0o600);
    try {
      mayHaveIssued = true;
      const { secretText, keyId } = await addPassword(o.tid, path);
      writeFileSync(fd, secretText);
      fsyncSync(fd);
      // Only persist the expected credential ID after the secret has been saved.
      writeFileSync(pin, keyId + "\n");
      fsyncSync(pin);
    } catch (error) {
      if (error instanceof RequestRejected) {
        mayHaveIssued = false;
        throw error;
      }
      throw new SetupError("A client secret may have been created. Inspect the application's credentials before retrying.");
    } finally {
      closeOutput(pin, o.keyIdFile, !mayHaveIssued);
    }
  } finally {
    closeOutput(fd, o.file, !mayHaveIssued);
  }
}

const marker = "m365mcp-setup";
export async function run(args: string[]) {
  const o = options(args);
  if (!o) return;
  await resolvePolicy(o.tenants, o.subjects, o.upns);
  const api = directory(o.tid, o.desired);
  if (o.uami) api.checkUami(o.uami);
  const resourceAccess = o.desired.map(value => {
    const id = api.scopes.get(value);
    requireCondition(id, "Not an enabled Microsoft Graph delegated scope: " + value);
    return { id, type: "Scope" };
  });
  const requiredResourceAccess = [{ resourceAppId: graphId, resourceAccess }];
  console.log("Home tenant " + o.tid + ", registration " + (o.client ?? o.name));
  const bootstrap = o.phase === "bootstrap";
  const filter = o.client ? "appId eq '" + o.client + "'" : "displayName eq '" + o.name + "'";
  let reg = api.findApp(filter);
  requireCondition(reg ? (o.client ? reg.app.appId === o.client : reg.app.tags.includes(marker)) : bootstrap && !o.client,
    "Registration missing or unmanaged. Verify the dedicated app and target its --client-id");
  const active = reg && checkCredential(reg, o);
  if (o.phase === "finalize" && o.mode === "secret" && !active) {
    requireCondition(o.file, "Supply --secret-file for initial secret issuance");
  }
  const callback = bootstrap && active && reg ? reg.app.web.redirectUris[0] : o.callback;
  if (bootstrap && active && reg) {
    const url = callback && URL.parse(callback);
    requireCondition(url && url.protocol === "https:" && callback === url.origin + "/callback" &&
      reg.app.web.redirectUris.length === 1, "Use finalize to repair the callback");
  }
  let principal = reg && api.findPrincipal(reg.app.appId);
  const consent = principal?.consent;
  const requiredChanged = diff("Required permissions", reg?.required ?? [], o.desired);
  const consentChanged = diff("Home admin consent", consent?.scope.trim().split(/\s+/).filter(Boolean) ?? [], o.desired);
  const changes = requiredChanged || consentChanged || o.changed;
  if (o.phase === "verify") {
    requireCondition(!changes, "Delegated scope drift");
  } else {
    requireCondition(!(bootstrap && active && changes), "Use finalize and pin the credential to update live scopes");
    if (changes) await confirm(o.approve);
    const issues = reg && drift(reg.app, callback);
    const updateClaims = !issues || issues.some(issue => issue.endsWith(" claim"));
    const updatePlatforms = !issues || issues.some(issue => !issue.endsWith(" claim"));
    const body = {
      ...(updatePlatforms ? { ...hardening, web: platform(callback ? [callback] : []) } : {}),
      ...(updateClaims ? { optionalClaims: managedClaims(reg?.app.optionalClaims) } : {}),
      ...(requiredChanged ? { requiredResourceAccess } : {}),
    };
    if (!reg) {
      const created = z.object({ appId: guid }).parse(api.rest("/applications", "POST",
        { ...body, displayName: o.name, tags: [marker] }));
      console.log("Created registration " + created.appId);
      reg = api.findApp("appId eq '" + created.appId + "'");
      requireCondition(reg?.app.appId === created.appId, "Created registration not yet visible. Retry bootstrap");
    } else if (requiredChanged || issues?.length) {
      api.rest(reg.path, "PATCH", body);
    }
    if (!principal) {
      api.rest("/servicePrincipals", "POST", { appId: reg.app.appId });
      principal = api.findPrincipal(reg.app.appId);
      requireCondition(principal && !principal.consent, "New service principal unavailable or already consented");
    }
    if (!bootstrap && !active) {
      if (o.mode === "secret") await issuePassword(o, reg.path);
      else api.rest(reg.path + "/federatedIdentityCredentials", "POST", {
        name: ficName, issuer: issuer(o.tid), subject: o.uami, audiences: ["api://AzureADTokenExchange"],
      });
    }
    const clientId = reg.app.appId;
    reg = api.findApp("appId eq '" + clientId + "'");
    requireCondition(reg?.app.appId === clientId, "Registration unavailable on readback");
  }

  requireCondition(reg && principal, "Missing application or service principal");
  const issues = drift(reg.app, callback);
  requireCondition(!issues.length, "Registration drift: " + issues.join(", "));
  requireCondition(checkCredential(reg, o) || bootstrap, "Missing credential");
  requireCondition(equal(reg.required, o.desired), "Required permissions did not converge");
  if (o.phase !== "verify" && consentChanged) {
    const scope = o.desired.join(" ");
    if (consent) api.rest("/oauth2PermissionGrants/" + consent.id, "PATCH", { scope });
    else api.rest("/oauth2PermissionGrants", "POST", {
      clientId: principal.id, consentType: "AllPrincipals", resourceId: api.resourceId, scope,
    });
    const verified = api.findPrincipal(reg.app.appId);
    requireCondition(verified?.consent && equal(verified.consent.scope.split(" "), o.desired),
      "Admin consent did not converge. Check directory replication and retry");
  }
  if (o.phase !== "verify" && o.changed) {
    const tmp = new URL(lock.href + "." + randomBytes(8).toString("hex"));
    writeFileSync(tmp, JSON.stringify(o.desired, null, 2) + "\n", { flag: "wx" });
    renameSync(tmp, lock);
  }
  console.log("ENTRA_CLIENT_ID=" + reg.app.appId);
  if (!bootstrap && callback) {
    const url = new URL(authority + "organizations/v2.0/adminconsent");
    url.search = new URLSearchParams({ client_id: reg.app.appId, redirect_uri: callback,
      scope: "https://graph.microsoft.com/.default", state: randomBytes(32).toString("base64url") }).toString();
    console.log("External admin consent URL (share only with approved tenant admins): " + url.href);
  }
}

if (import.meta.main) {
  run(process.argv.slice(2)).catch(error => {
    console.error(error instanceof SetupError ? error.message :
      "Invalid setup arguments, unsafe directory state, malformed permissions or request failure");
    process.exitCode = 1;
  });
}
