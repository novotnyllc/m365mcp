import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import test from "node:test";
import { fileURLToPath } from "node:url";
import { policy } from "@m365mcp/broker/src/state.ts";
import { deploymentPolicy, packPolicy, unpackPolicy } from "../src/deployed-policy.ts";
import { programRight } from "../src/program-policy.ts";
import { releasePins } from "../src/release-pins.ts";
import { release } from "../src/release-selection.ts";

const hash = json => createHash("sha256").update(JSON.stringify(json)).digest("hex");
const prefix = "m365-v1.";
const tenant = crypto.randomUUID();
const identity = crypto.randomUUID();
const label = "Équipe privée・テスト";
const all = [...release.rights, programRight, ...release.programRights].map(r => r.id);
const plain = (rights = all) => ({
  version: "synthetic",
  tenants: { [tenant]: {
    label, invited: [identity], rights, approved: [...release.delegatedScopes], reviewed: [...release.delegatedScopes],
  } },
});
const raw = JSON.stringify(plain());
const packed = packPolicy(raw);
const inspect = value => JSON.parse(value.slice(prefix.length));
const env = { ISSUER: "https://sample.example", ENTRA_CLIENT_ID: crypto.randomUUID() };

test("the deployed inventory is a bounded, release-specific encoding of only the explicit rights", t => {
  const ids = all.toSorted();
  const expected = plain(ids);
  assert.ok(all.length >= 1000);
  assert.ok(Buffer.byteLength(raw) > 5000 && Buffer.byteLength(packed) < 5000);
  t.diagnostic(all.length + " choices, " + Buffer.byteLength(raw) + " source bytes, " + Buffer.byteLength(packed) + " deployed bytes");
  assert.equal(packPolicy(JSON.stringify(plain(all.toReversed()))), packed);
  const decoded = unpackPolicy(packed);
  assert.deepEqual(JSON.parse(decoded), expected);
  assert.equal(deploymentPolicy(packed), decoded);
  assert.equal(deploymentPolicy(raw), raw);
  assert.deepEqual(policy({ ...env, BROKER_POLICY: decoded }), expected);
  assert.throws(() => policy({ ...env, BROKER_POLICY: packed }));
  const envelope = inspect(packed);
  assert.equal(envelope.snapshot, hash(releasePins));
  assert.equal(envelope.map, hash(ids));
  assert.equal(envelope.count, ids.length);
  assert.equal(envelope.hash, hash(JSON.parse(decoded)));
  for (const selection of [[], [ids[0], ids[7], ids[8], ids.at(-1)],
    release.rights.map(right => right.id), [programRight.id], ["mail.read", "mail.send"]]) {
    const source = plain(selection);
    source.tenants[tenant].approved = ["User.Read"];
    source.tenants[tenant].reviewed.reverse();
    const value = packPolicy(JSON.stringify(source));
    const bits = Buffer.from(inspect(value).tenants[tenant].rights.bits, "base64url");
    assert.deepEqual(ids.filter((_, i) => (bits[Math.floor(i / 8)] >> (i % 8)) & 1), selection.toSorted());
    source.tenants[tenant].rights.sort();
    assert.deepEqual(JSON.parse(unpackPolicy(value)), source);
  }
  const empty = '{"version":"closed","tenants":{}}';
  assert.equal(unpackPolicy(packPolicy(empty)), empty);
});

test("ambiguous sources, unsupported authority, duplicate fields and oversized UTF-8 all fail closed", () => {
  for (const values of [["*"], ["all"], ["Mail.Read"], ["mail.read", "mail.read"], ["unknown.action"], [null]]) {
    assert.throws(() => packPolicy(JSON.stringify(plain(values))), /Invalid deployed policy/);
  }
  for (const patch of [
    { approved: ["not.reviewed"] }, { reviewed: ["Unknown.Scope"], approved: [] },
    { invited: [identity, identity] }, { invited: ["anyone"] }, { label: "" }, { label: "unsafe\nname" },
    { unexpected: true }, { approved: ["Mail.Read", "Mail.Read"] },
  ]) {
    const source = plain();
    Object.assign(source.tenants[tenant], patch);
    assert.throws(() => packPolicy(JSON.stringify(source)), /Invalid deployed policy/);
  }
  for (const value of [
    raw.replace('"version":', '"version":"test","version":'),
    raw.replace('"rights":', '"righ\\u0074s":[],"rights":'),
    raw.replace(tenant, "__proto__"), raw.replace(tenant, "invalid"),
    raw.replace('"tenants":', '"format":"packed","tenants":'),
    JSON.stringify({ version: "empty", tenants: [] }),
  ]) {
    assert.throws(() => packPolicy(value));
    assert.throws(() => deploymentPolicy(value));
  }
  assert.throws(() => packPolicy(raw.replace("synthetic", "語".repeat(1000))));
});

test("snapshot or map drift, stale integrity, altered bits and noncanonical representations are rejected", () => {
  const selected = packPolicy(JSON.stringify(plain(["mail.read"])));
  const mutations = [
    e => { e.snapshot = hash({ ...releasePins, readTransport: "different" }); },
    e => { e.map = hash([...all, "future.action"].sort()); },
    e => { e.map = hash(all.toSorted().reverse()); },
    e => { e.count++; },
    e => { e.version = "other"; },
    e => { e.hash = "a".repeat(64); },
    e => { e.tenants[tenant].label += "a"; },
    e => { e.tenants[tenant].invited.push(crypto.randomUUID()); },
    e => { e.tenants[tenant].rights.count++; },
    e => { e.tenants[tenant].rights.extra = []; },
    e => { e.tenants[tenant].rights.bits += "="; },
    e => { e.tenants[tenant].rights.bits = e.tenants[tenant].rights.bits.slice(1); },
    e => { e.tenants[tenant].rights.bits = inspect(packPolicy(JSON.stringify(plain(["mail.send"])))).tenants[tenant].rights.bits; },
  ];
  for (const mutate of mutations) {
    const e = inspect(selected);
    mutate(e);
    assert.throws(() => deploymentPolicy(prefix + JSON.stringify(e)), /Invalid deployed policy/);
  }
  for (const value of [raw, selected.slice(prefix.length), selected + "\n", selected.replace(prefix, "m365-v2."),
    selected.replace('"count":', '"count":1,"count":'), selected.replace('"snapshot"', '"Snapshot"')]) {
    assert.throws(() => unpackPolicy(value));
    if (value !== raw) assert.throws(() => deploymentPolicy(value));
  }
  // Nonzero unused bits can otherwise survive permissive base64 decoding.
  const sparse = inspect(selected);
  const rights = sparse.tenants[tenant].rights;
  if (all.length % 8) {
    const bits = Buffer.from(rights.bits, "base64url");
    bits[bits.length - 1] |= 128;
    rights.bits = bits.toString("base64url");
  } else if (rights.bits.length % 4) {
    const alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_";
    const variant = rights.bits.slice(0, -1) + alphabet[alphabet.indexOf(rights.bits.at(-1)) + 1];
    assert.deepEqual(Buffer.from(variant, "base64url"), Buffer.from(rights.bits, "base64url"));
    rights.bits = variant;
  } else rights.bits += "AA";
  assert.throws(() => unpackPolicy(prefix + JSON.stringify(sparse)));
});

test("offline pack and verify accept only private stdin and never print input on failure", () => {
  const script = fileURLToPath(new URL("../scripts/deployed-policy.mjs", import.meta.url));
  const run = (input, ...args) => spawnSync(process.execPath,
    ["--permission", "--allow-fs-read=" + process.cwd(), script, ...args],
    { input, encoding: "utf8", env: { BROKER_POLICY: "ignored", ISSUER: "ignored" } });
  const result = run(raw, "pack");
  assert.equal(result.status, 0);
  assert.equal(result.stdout, packed);
  assert.equal(result.stderr, "");
  const verified = run(packed, "verify");
  assert.equal(verified.status, 0);
  assert.equal(verified.stderr, "");
  assert.equal(verified.stdout, "Verified.\n");
  for (const [input, ...args] of [[raw, "verify"], [packed, "pack"], [raw, "pack", "--env"],
    [raw.slice(0, -1), "pack"], [packed + "x", "verify"], [Buffer.of(255), "pack"], [Buffer.alloc(1024 * 1024 + 1), "pack"]]) {
    const failed = run(input, ...args);
    assert.equal(failed.status, 1);
    assert.equal(failed.stdout, "");
    assert.equal(failed.stderr, "Policy operation failed.\n");
  }
});
