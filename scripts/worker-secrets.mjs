// The only secret-bearing channels are the private producer pipe and Wrangler stdin.
import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import { readFileSync, realpathSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { isDeepStrictEqual } from "node:util";
import { parseUniqueJSON } from "../packages/broker/src/body.ts";
import { hasWorkerPins } from "../packages/broker/src/entra.ts";
import { Keyring, policy } from "../packages/broker/src/state.ts";

const root = resolve(import.meta.dirname, "..");
const limit = 1024 * 1024;
const check = ok => { if (!ok) throw Error(); };
const sha256 = bytes => createHash("sha256").update(bytes).digest("hex");
const decode = bytes => new TextDecoder("utf8", { fatal: true, ignoreBOM: true }).decode(bytes);

export async function stage(bytes, edition, phase, format, oidcWorkerIdSHA256) {
  check(bytes.length <= limit && ["mail", "expanded", "scope-ferry", "backend"].includes(edition));
  check(["bootstrap", "pinned"].includes(phase));
  check(format === "plain" || (format === "packed" && edition === "expanded" && phase === "pinned"));
  const values = parseUniqueJSON(decode(bytes));
  const backend = edition === "backend";
  const prefix = backend ? "BACKEND" : "ENTRA";
  const names = backend ? ["TENANT_ID", "INVITED_OID", "BROKER_APP_ID", "BACKEND_APP_ID"] :
    ["ISSUER", "ENTRA_CLIENT_ID", "BROKER_KEYS", "BROKER_POLICY"];
  if (edition === "scope-ferry") names.push("BACKEND_APP_ID");
  if (phase === "pinned") names.push(prefix + "_OIDC_ISSUER", prefix + "_OIDC_SUBJECT");
  check(isDeepStrictEqual(Object.keys(values).sort(), names.sort()));
  check(Object.values(values).every(v => typeof v === "string" && v.trim() && v.isWellFormed()));
  if (phase === "pinned") {
    const assertionSubject = values[prefix + "_OIDC_SUBJECT"];
    check(hasWorkerPins({ assertionIssuer: values[prefix + "_OIDC_ISSUER"], assertionSubject }));
    // The fixture authenticates the Ferry broker, so use the broker’s ID.
    check(sha256(assertionSubject.slice("worker:".length)) === oidcWorkerIdSHA256);
  }
  if (!backend) {
    parseUniqueJSON(values.BROKER_KEYS);
    check(new Keyring(values, "validation").active);
    const plain = parseUniqueJSON(values.BROKER_POLICY);
    policy(values);
    if (phase === "bootstrap") check(Object.keys(plain.tenants).length === 0);
    values.BROKER_POLICY = JSON.stringify(plain);
    if (edition === "expanded") {
      const { deploymentPolicy, packPolicy } = await import("../apps/m365/src/deployed-policy.ts");
      if (format === "packed") {
        values.BROKER_POLICY = packPolicy(values.BROKER_POLICY);
        for (const tenant of Object.values(plain.tenants)) tenant.rights.sort();
      }
      check(isDeepStrictEqual(parseUniqueJSON(deploymentPolicy(values.BROKER_POLICY)), plain));
    }
  }
  check(Object.values(values).every(v => Buffer.byteLength(v) < 5000));
  return Buffer.from(JSON.stringify(values));
}

async function stdin() {
  check(!process.stdin.isTTY);
  const chunks = [];
  let size = 0;
  for await (const chunk of process.stdin) {
    size += chunk.length;
    check(size <= limit);
    chunks.push(chunk);
  }
  return Buffer.concat(chunks);
}

// A producer may emit complete JSON before failing. Wait for its final exit
// status and validate the whole packet before even starting the uploader.
export async function run(argv, exec = spawnSync) {
  const args = [...argv];
  const oidcWorkerIdSHA256 = args[2] === "pinned" ? args.pop() : undefined;
  if (args[2] === "pinned") check(/^[0-9a-f]{64}$/.test(oidcWorkerIdSHA256));
  const [action, edition, phase, format, cfg, pin, item] = args;
  if (action === "verify" && args.length === 4) {
    await stage(await stdin(), edition, phase, format, oidcWorkerIdSHA256);
    return "Verified.";
  }
  check(args.length === 7 && ((action === "deploy" && phase === "bootstrap") ||
    (action === "upload" && phase === "pinned")));
  check(process.cwd() === root && item && !item.startsWith("-") && !process.env.NODE_DEBUG && !process.env.NODE_OPTIONS);
  check(format === "plain" || (format === "packed" && edition === "expanded" && phase === "pinned"));
  const { HOME, PATH, TMPDIR, CLOUDFLARE_ACCOUNT_ID } = process.env;
  check(/^[0-9a-f]{32}$/.test(CLOUDFLARE_ACCOUNT_ID));
  const path = resolve(cfg);
  const dir = { mail: "apps/m365", expanded: "apps/m365", "scope-ferry": "apps/scope-ferry", backend: "scripts/fixtures/backend" };
  function config() {
    check(path.endsWith(".jsonc") && realpathSync(path) === path && dirname(path) === resolve(dir[edition], "private"));
    const data = readFileSync(path);
    check(sha256(data) === pin);
    const main = edition === "expanded" ? "../src/release.ts" : edition === "backend" ? "../index.ts" : "../src/index.ts";
    const config = parseUniqueJSON(decode(data));
    check(config.main === main && Array.isArray(config.routes) && config.routes.length <= 1);
    return config.routes[0];
  }
  config();
  const pipe = { stdio: "pipe", maxBuffer: limit };
  const source = exec("pass", ["show", item], { ...pipe, env: { HOME, PATH, TMPDIR } });
  check(!source.error && source.status === 0);
  const input = await stage(source.stdout, edition, phase, format, oidcWorkerIdSHA256);
  const route = config();
  const values = parseUniqueJSON(decode(input));
  if (route !== undefined) {
    check(route?.custom_domain === true && typeof route.pattern === "string" && values.ISSUER === "https://" + route.pattern);
  }
  if (phase === "pinned") {
    const prefix = edition === "backend" ? "BACKEND" : "ENTRA";
    check(values[prefix + "_OIDC_ISSUER"] === "https://oidc.cloudflare.com/accounts/" + CLOUDFLARE_ACCOUNT_ID);
  }
  const command = action === "deploy" ? ["deploy"] : ["versions", "upload"];
  const env = { HOME, PATH, TMPDIR, CLOUDFLARE_ACCOUNT_ID, CI: "true", NO_COLOR: "1",
    WRANGLER_SEND_METRICS: "false", WRANGLER_LOG_SANITIZE: "true", WRANGLER_WRITE_LOGS: "false" };
  const result = exec(process.execPath, [resolve("node_modules/wrangler/bin/wrangler.js"),
    ...command, "--config", path, "--secrets-file", "/dev/stdin"], { ...pipe, env, input });
  check(!result.error && result.status === 0);
  const ids = [...decode(result.stdout).matchAll(/^(?:Current|Worker) Version ID: ([0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12})\s*$/gm)];
  check(ids.length === 1);
  return ids[0][1];
}

if (import.meta.main) {
  try {
    console.log(await run(process.argv.slice(2)));
  } catch {
    console.error(process.argv[2] === "verify" ? "Worker secret verification failed." :
      "Worker publication failed. Check deployment state before retrying.");
    process.exitCode = 1;
  }
}
