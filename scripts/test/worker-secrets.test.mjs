import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { createHash, randomUUID } from "node:crypto";
import { mkdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { resolve } from "node:path";
import { test } from "node:test";
import { releasePolicy } from "../../apps/m365/scripts/release-policy.mjs";
import { unpackPolicy } from "../../apps/m365/src/deployed-policy.ts";
import { run, stage } from "../worker-secrets.mjs";

const catalog = releasePolicy();
const tid = randomUUID(), account = "a".repeat(32);
const workerId = randomUUID();
const digest = value => createHash("sha256").update(value).digest("hex");
const workerPin = digest(workerId);
const encode = value => Buffer.from(JSON.stringify(value));
const all = [...catalog.rights, ...catalog.programs].map(r => r.id).reverse();
function broker(rights = ["mail.read"]) {
  const tenant = {
    label: "例".repeat(128), invited: [randomUUID()], approved: catalog.delegatedScopes,
    reviewed: catalog.delegatedScopes, rights,
  };
  return {
    BROKER_POLICY: JSON.stringify({ version: randomUUID(), tenants: { [tid]: tenant } }, null, 2),
    ISSUER: "https://example.invalid", ENTRA_CLIENT_ID: randomUUID(),
    BROKER_KEYS: JSON.stringify({ active: "synthetic", keys: { synthetic: "A".repeat(43) } }),
    ENTRA_OIDC_ISSUER: "https://oidc.cloudflare.com/accounts/" + account, ENTRA_OIDC_SUBJECT: "worker:" + workerId,
  };
}

test("a single bounded secret round-trips the explicit catalog, a subset and no program opt-ins", async () => {
  for (const rights of [all, all.filter(id => !id.endsWith(".programs")), ["mail.read"], []]) {
    const before = broker(rights);
    const expected = JSON.parse(before.BROKER_POLICY);
    const wire = await stage(encode(before), "expanded", "pinned", "packed", workerPin);
    const after = JSON.parse(wire);
    assert.ok(Buffer.byteLength(after.BROKER_POLICY) < 5000);
    assert.deepEqual(after, { ...before, BROKER_POLICY: after.BROKER_POLICY });
    expected.tenants[tid].rights.sort();
    assert.deepEqual(JSON.parse(unpackPolicy(after.BROKER_POLICY)), expected);
    if (rights === all) {
      assert.ok(Buffer.byteLength(JSON.stringify(expected)) > 5000);
      await assert.rejects(stage(encode(before), "expanded", "pinned", "plain", workerPin));
    }
  }
});

test("mail, expanded, Ferry and backend keep their own exact plain bindings", async () => {
  const base = broker();
  const fixture = { TENANT_ID: tid, INVITED_OID: randomUUID(), BROKER_APP_ID: randomUUID(), BACKEND_APP_ID: randomUUID(),
    BACKEND_OIDC_ISSUER: base.ENTRA_OIDC_ISSUER, BACKEND_OIDC_SUBJECT: base.ENTRA_OIDC_SUBJECT };
  const ferry = { ...broker(["fixture.read"]), BACKEND_APP_ID: fixture.BACKEND_APP_ID };
  const policy = JSON.parse(ferry.BROKER_POLICY);
  policy.tenants[tid].approved = policy.tenants[tid].reviewed = ["Fixture.Read"];
  ferry.BROKER_POLICY = JSON.stringify(policy);
  for (const [edition, input] of [["mail", base], ["expanded", base], ["scope-ferry", ferry], ["backend", fixture]]) {
    const output = JSON.parse(await stage(encode(input), edition, "pinned", "plain", workerPin));
    const expected = { ...input };
    if (expected.BROKER_POLICY) expected.BROKER_POLICY = JSON.stringify(JSON.parse(expected.BROKER_POLICY));
    assert.deepEqual(output, expected);
    for (const key of Object.keys(input)) await assert.rejects(stage(encode({ ...input, [key]: undefined }), edition, "pinned", "plain", workerPin));
    await assert.rejects(stage(encode(input), edition, "bootstrap", "plain"));
    if (edition !== "expanded") await assert.rejects(stage(encode(input), edition, "pinned", "packed", workerPin));
  }
});

test("pinned staging requires the exact OIDC source Worker, including Ferry for the fixture", async () => {
  const base = broker();
  const fixture = { TENANT_ID: tid, INVITED_OID: randomUUID(), BROKER_APP_ID: randomUUID(), BACKEND_APP_ID: randomUUID(),
    BACKEND_OIDC_ISSUER: base.ENTRA_OIDC_ISSUER, BACKEND_OIDC_SUBJECT: base.ENTRA_OIDC_SUBJECT };
  for (const [edition, input] of [["mail", base], ["backend", fixture]]) {
    for (const pin of [undefined, digest(randomUUID()), digest("worker:" + workerId)]) {
      await assert.rejects(stage(encode(input), edition, "pinned", "plain", pin));
    }
    await stage(encode(input), edition, "pinned", "plain", workerPin);
  }
});

test("reject oversized UTF-8, ambiguous input, unexpected bindings and invitations during bootstrap", async () => {
  const original = broker();
  for (const input of [encode({ ...original, LOADER: "x" }), encode({ ...original, BROKER_POLICY: '{"version":1,"version":2}' }),
    encode({ ...original, BROKER_POLICY: JSON.stringify({ version: "例".repeat(1700), tenants: {} }) }),
    Buffer.from('{"ISSUER":"other",' + JSON.stringify(original).slice(1)), Buffer.from([255]), Buffer.alloc(1048577)]) {
    await assert.rejects(stage(input, "mail", "pinned", "plain", workerPin));
  }
  delete original.ENTRA_OIDC_ISSUER;
  delete original.ENTRA_OIDC_SUBJECT;
  await assert.rejects(stage(encode(original), "mail", "bootstrap", "plain"));
  original.BROKER_POLICY = JSON.stringify({ version: "closed", tenants: {} });
  assert.deepEqual(JSON.parse(await stage(encode(original), "mail", "bootstrap", "plain")), original);
});

test("verification reads only private stdin and emits no input or parser diagnostics", () => {
  const values = broker(all);
  for (const [data, expected] of [[encode(values), 0], [encode({ ...values, EXTRA: randomUUID() }), 1], [Buffer.from(values.BROKER_KEYS), 1]]) {
    const result = spawnSync(process.execPath, ["--permission", "--allow-fs-read=" + process.cwd(),
      "scripts/worker-secrets.mjs", "verify", "expanded", "pinned", "packed", workerPin], { input: data, encoding: "utf8", env: {} });
    assert.equal(result.status, expected);
    assert.equal(result.stdout, expected ? "" : "Verified.\n");
    assert.equal(result.stderr, expected ? "Worker secret verification failed.\n" : "");
  }
});

test("wait for producer success and send only one validated packet to the locked Wrangler path", async t => {
  const input = broker(all), id = randomUUID();
  const path = resolve("apps/m365/private", randomUUID() + ".jsonc");
  mkdirSync(resolve("apps/m365/private"), { recursive: true });
  const cfg = JSON.stringify({ main: "../src/release.ts", routes: [] });
  writeFileSync(path, cfg, { flag: "wx" });
  t.after(() => rmSync(path));
  const pin = digest(cfg);
  const args = ["upload", "expanded", "pinned", "packed", path, pin, "example", workerPin];
  const prior = process.env.CLOUDFLARE_ACCOUNT_ID;
  process.env.CLOUDFLARE_ACCOUNT_ID = account;
  t.after(() => {
    if (prior === undefined) delete process.env.CLOUDFLARE_ACCOUNT_ID;
    else process.env.CLOUDFLARE_ACCOUNT_ID = prior;
  });
  const bytes = await stage(encode(input), "expanded", "pinned", "packed", workerPin);
  let calls = 0;
  function fake(program, argv, options) {
    calls++;
    assert.equal(options.stdio, "pipe");
    if (program === "pass") {
      assert.deepEqual(argv, ["show", "example"]);
      return { status: 0, stdout: encode(input) };
    }
    assert.equal(program, process.execPath);
    assert.deepEqual(argv, [resolve("node_modules/wrangler/bin/wrangler.js"), "versions", "upload", "--config", path, "--secrets-file", "/dev/stdin"]);
    assert.equal(options.env.WRANGLER_WRITE_LOGS, "false");
    assert.equal(options.env.WRANGLER_SEND_METRICS, "false");
    assert.ok(!Object.values(options.env).some(v => Object.values(input).includes(v)));
    assert.deepEqual(options.input, bytes);
    return { status: 0, stdout: Buffer.from(input.BROKER_POLICY + "\nWorker Version ID: " + id + "\n") };
  }
  assert.equal(await run(args, fake), id);
  assert.equal(calls, 2);
  for (const invalid of [{ status: 1, stdout: encode(input) }, { status: 0, stdout: encode({ ...input, EXTRA: "x" }) }]) {
    calls = 0;
    await assert.rejects(run(args, () => { calls++; return invalid; }));
    assert.equal(calls, 1);
  }
  await assert.rejects(run(args, (program, argv, options) => program === "pass" ? fake(program, argv, options) :
    { status: 0, stdout: Buffer.from(("Worker Version ID: " + id + "\n").repeat(2)) }));
  const closed = broker();
  delete closed.ENTRA_OIDC_ISSUER;
  delete closed.ENTRA_OIDC_SUBJECT;
  closed.BROKER_POLICY = JSON.stringify({ version: "closed", tenants: {} });
  assert.equal(await run(["deploy", "expanded", "bootstrap", "plain", path, pin, "example"], (program, argv, options) => {
    if (program === "pass") return { status: 0, stdout: encode(closed) };
    assert.deepEqual(argv.slice(1), ["deploy", "--config", path, "--secrets-file", "/dev/stdin"]);
    assert.deepEqual(JSON.parse(options.input), closed);
    return { status: 0, stdout: Buffer.from("Current Version ID: " + id + "\n") };
  }), id);
  calls = 0;
  await assert.rejects(run(args.slice(0, -1), fake));
  assert.equal(calls, 0);
  await assert.rejects(run(args.with(-1, digest(randomUUID())), fake));
  assert.equal(calls, 1);
  for (const pattern of ["other.invalid", "example.invalid"]) {
    const routed = JSON.stringify({ main: "../src/release.ts", routes: [{ pattern, custom_domain: true }] });
    writeFileSync(path, routed);
    calls = 0;
    const command = run(args.with(5, digest(routed)), fake);
    if (pattern === "other.invalid") {
      await assert.rejects(command);
      assert.equal(calls, 1);
    } else assert.equal(await command, id);
  }
  writeFileSync(path, cfg + " ");
  calls = 0;
  await assert.rejects(run(args, fake));
  assert.equal(calls, 0);
});

test("published operator recipes keep verification and deployment separate", () => {
  const deploy = readFileSync("docs/deploy.md", "utf8");
  const operations = readFileSync("docs/operations.md", "utf8");
  assert.match(deploy, /node scripts\/worker-secrets.mjs verify/);
  assert.match(deploy, /node scripts\/worker-secrets.mjs deploy/);
  assert.match(operations, /node scripts\/worker-secrets.mjs upload/);
  assert.equal(operations.split(' "$OIDC_WORKER_ID_SHA256"').length, 3);
  assert.doesNotMatch(deploy + operations, /worker_secrets\s*\||--secrets-file\s+\S+\.json/);
});
