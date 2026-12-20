// Release entry point. Use only Node built-ins until the signed tree has been
// reconstructed. Never run the checkout's build scripts or installed packages.
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { createHash } from "node:crypto";
import { lstatSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from "node:fs";
import { homedir, tmpdir } from "node:os";
import { dirname, join, resolve } from "node:path";

const sha256 = bytes => createHash("sha256").update(bytes).digest("hex");
const repository = resolve(import.meta.dirname, "../..");
const editions = { mail: "apps/m365", expanded: "apps/m365", "scope-ferry": "apps/scope-ferry", backend: "scripts/fixtures/backend" };
const pipe = { stdio: "pipe", maxBuffer: 64 * 1024 * 1024 };

// Diagnostics identify the failing stage without echoing paths, configuration or commands.
let stage = "arguments and private configuration pin";

function extract(source, commit, signers) {
  stage = "checkout and SSH signature";
  assert.match(commit, /^[0-9a-f]{40}$/);
  assert(lstatSync(signers).isFile());
  const git = (args, input) => execFileSync("git", [
    "--no-replace-objects", "-C", repository, "-c", "gpg.ssh.allowedSignersFile=" + signers, ...args,
  ], { ...pipe, input });
  assert.equal(git(["rev-parse", "HEAD"]).toString().trim(), commit, "Wrong checkout");
  const signature = git(["cat-file", "commit", commit]).toString().split("\n\n")[0];
  assert.match(signature, /^gpgsig -----BEGIN SSH SIGNATURE-----$/m);
  git(["verify-commit", commit]);
  stage = "signed blobs and working tree";
  // Avoid archive filters, export-ignore, symlinks and untracked inputs.
  const listing = git(["ls-tree", "-rz", commit]);
  const files = listing.toString().split("\0").slice(0, -1).map(line => {
    const match = /^100644 blob ([a-f0-9]{40})\t([^\t\n]+)$/.exec(line);
    assert(match && !match[2].split("/").some(p => ["", ".", "..", ".git", "node_modules"].includes(p)));
    return { id: match[1], path: match[2] };
  });
  const blobs = git(["cat-file", "--batch"], files.map(f => f.id + "\n").join(""));
  let offset = 0;
  for (const file of files) {
    const header = blobs.indexOf(10, offset);
    const [id, type, size] = blobs.toString("ascii", offset, header).split(" ");
    assert(header >= offset && id === file.id && type === "blob" && /^\d+$/.test(size));
    const bytes = blobs.subarray(header + 1, header + 1 + Number(size));
    offset = header + 2 + bytes.length;
    assert.equal(blobs[offset - 1], 10);
    assert.equal(createHash("sha1").update("blob " + size + "\0").update(bytes).digest("hex"), id);
    // The operator later invokes Wrangler from the checkout. Refuse changed
    // tracked inputs there, but only build from isolated Git objects here.
    const local = join(repository, file.path);
    assert(realpathSync(local) === local && lstatSync(local).isFile() && readFileSync(local).equals(bytes));
    const path = join(source, file.path);
    mkdirSync(dirname(path), { recursive: true });
    writeFileSync(path, bytes, { flag: "wx" });
  }
  assert.equal(offset, blobs.length);
  assert(files.some(file => join(repository, file.path) === import.meta.filename));
  return {
    commit, tree: git(["rev-parse", commit + "^{tree}"]).toString().trim(),
    blobs: files.length, inventory: sha256(listing), lock: sha256(readFileSync(join(source, "package-lock.json"))),
  };
}

export function reviewOptions(mode, edition, rest) {
  const args = [...rest];
  let workerIdSHA256;
  if (args.at(-2) === "--activation") {
    workerIdSHA256 = args.pop();
    args.pop();
    assert(/^[a-f0-9]{64}$/.test(workerIdSHA256));
  }
  let programs;
  if (args.at(-3) === "--programs") {
    const [, seal, monthlyLimit] = args.splice(-3);
    assert(edition === "expanded" && /^[a-f0-9]{64}\.[a-f0-9]{64}$/.test(seal));
    assert(/^(?:[1-9]\d{0,2}|1000)$/.test(monthlyLimit));
    programs = { seal, monthlyLimit };
  }
  assert(args.length === 0 || args.length === 3);
  const [version, phase, namespace] = args;
  if (version !== undefined) {
    assert(mode === "verify" && /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/.test(version));
    assert(phase === "pinned" || (phase === "bootstrap" && !programs));
    assert(edition === "backend" ? namespace === "-" : /^[a-f0-9]{64}$/.test(namespace));
  }
  if (workerIdSHA256) assert(phase === "pinned");
  const purpose = workerIdSHA256 ? "activation" : phase === "pinned" ? "pinned-readback" : phase ?? "artifact";
  return { version, phase, namespace, programs, purpose, workerIdSHA256 };
}

function run([mode, commit, signers, edition, config, pin, output, approval, ...rest]) {
  assert.equal(process.version, "v26.15.0");
  assert.equal(realpathSync(process.cwd()), repository);
  assert(["prepare", "verify"].includes(mode) && Object.hasOwn(editions, edition));
  assert(edition === "expanded" ? /^[a-f0-9]{64}(?:\.[a-f0-9]{64}){2}$/.test(approval) : approval === "-");
  const review = reviewOptions(mode, edition, rest);
  const { version, phase, purpose } = review;
  const file = resolve(config);
  assert.equal(realpathSync(file), file);
  assert.equal(dirname(file), join(repository, editions[edition], "private"));
  assert(lstatSync(file).isFile() && /^[\w-]+\.jsonc$/.test(file.split("/").at(-1)));
  assert.equal(sha256(readFileSync(file)), pin);
  const root = mkdtempSync(join(tmpdir(), "signed-build-"));
  try {
    const source = join(root, "source");
    const evidence = extract(source, commit, resolve(signers));
    const home = join(root, "home");
    mkdirSync(home);
    // Reuse only the integrity-checked package cache. No inherited credentials,
    // npm configuration, Worker profiles, dotenv files or build overrides.
    const env = {
      PATH: process.env.PATH, HOME: home, XDG_CONFIG_HOME: home, CI: "true",
      npm_config_cache: resolve(process.env.npm_config_cache || join(homedir(), ".npm")),
      npm_config_userconfig: "/dev/null", npm_config_globalconfig: join(home, "npmrc"),
      WRANGLER_SEND_METRICS: "false", WRANGLER_WRITE_LOGS: "false", CLOUDFLARE_TELEMETRY_DISABLED: "1",
    };
    const options = { ...pipe, cwd: source, env };
    stage = "offline locked install";
    execFileSync("npm", ["ci", "--offline", "--ignore-scripts", "--no-audit", "--no-fund"], options);
    const args = ["scripts/test/qualification-artifacts.mjs", mode, edition, file, pin, resolve(output), approval, JSON.stringify(review)];
    stage = version ? "approval, rebuild and provider version" : "private config, approval, rebuild and artifacts";
    const result = execFileSync(process.execPath, args, {
      ...options, stdio: [version ? "inherit" : "ignore", "pipe", "pipe"],
    });
    assert.equal(sha256(readFileSync(file)), pin);
    stage = "release receipt";
    const { readback, ...artifacts } = JSON.parse(result);
    assert.equal(readback !== undefined, version !== undefined);
    const record = { ...evidence, edition, config: pin, ...artifacts };
    const path = join(output, "qualification.json");
    const receipt = JSON.stringify(record, null, 2) + "\n";
    if (mode === "prepare") writeFileSync(path, receipt, { flag: "wx" });
    else assert(readFileSync(path, "utf8") === receipt, "Prepared release drift");
    return { mode, purpose, ...record, ...(version && { version, phase, readback }) };
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
}

if (import.meta.main) {
  process.umask(0o077);
  try {
    if (process.argv.length < 10) {
      console.error("Usage: node scripts/test/qualification.mjs prepare|verify SHA SSH_SIGNERS EDITION CONFIG CONFIG_SHA256 OUTPUT APPROVAL [VERSION PHASE NAMESPACE_SHA256] [--programs SEAL MONTHLY_LIMIT] [--activation WORKER_ID_SHA256]");
      throw Error();
    }
    console.log(JSON.stringify(run(process.argv.slice(2)), null, 2));
  } catch {
    console.error("Signed artifact qualification failed during " + stage + ".");
    process.exitCode = 1;
  }
}
