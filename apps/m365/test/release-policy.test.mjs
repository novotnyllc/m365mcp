import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { createHash } from "node:crypto";
import test from "node:test";
import { fileURLToPath } from "node:url";
import { baseScopes, delegatedScopes as mailScopes } from "@m365mcp/graph/src/catalog.ts";
import { markdown, releasePolicy } from "../scripts/release-policy.mjs";
import { programRight } from "../src/program-policy.ts";
import { release } from "../src/release-selection.ts";

const digest = (value, format = "hex") => createHash("sha256").update(JSON.stringify(value)).digest(format);
const script = fileURLToPath(new URL("../scripts/release-policy.mjs", import.meta.url));
function run(args, env) {
  return spawnSync(process.execPath, ["--permission", "--allow-fs-read=" + process.cwd(), script, ...args], { encoding: "utf8", env });
}

test("release policy contains only the compiled rights, prerequisites and limits", () => {
  const { policyFingerprint, ...policy } = releasePolicy();
  assert.equal(policyFingerprint, digest(policy));
  assert.deepEqual(policy.locales, ["en", "es", "ja"]);
  assert.equal(policy.permittedSearch, !!release.search);
  const expected = [...release.rights, programRight, ...release.programRights];
  const exported = [...policy.rights, ...policy.programs];
  assert.deepEqual(exported.map(r => r.id).sort(), expected.map(r => r.id).sort());
  assert.ok(!exported.some(r => ["search.permitted", "files.textDownload", "mail.folders.markRead"].includes(r.id)));
  for (const right of expected) {
    const entry = exported.find(row => row.id === right.id);
    for (const key of ["effect", "revision", "mode", "requiresEligible"]) assert.equal(entry[key], right[key]);
    assert.deepEqual(entry.scopes, right.scopes.toSorted());
    assert.deepEqual(entry.requiresRights, right.requiresRights?.toSorted());
    const groups = deps => deps?.map(group => JSON.stringify(group.toSorted())).sort();
    assert.deepEqual(groups(entry.requiresAny), groups(right.requiresAny));
    assert.equal(entry.limitsFingerprint, typeof right.limits === "string" ? right.limits :
      right.limits === undefined ? null : digest(right.limits, "base64url"));
    if (entry.limitsFingerprint) assert.match(entry.limitsFingerprint, /^[A-Za-z0-9_-]{43}$/);
  }
  const graph = [...new Set([...baseScopes, ...release.rights.flatMap(r => r.scopes)])].sort();
  const union = ["openid", "profile", "offline_access", ...graph].sort();
  assert.deepEqual(policy.delegatedScopes, graph);
  assert.deepEqual(policy.scopeUnion, union);
  assert.equal(policy.scopeFingerprint, digest(union));
});

test("temporary Mail references revise local authority without broadening delegated consent", () => {
  const { rights } = releasePolicy();
  assert.deepEqual(mailScopes, ["User.Read", "Mail.Read", "Mail.ReadWrite", "Mail.Send"]);
  for (const [id, revision, scope] of [
    ["mail.read", "2", "Mail.Read"], ["mail.move", "2", "Mail.ReadWrite"],
    ["mail.createDraft", "3", "Mail.ReadWrite"], ["mail.createReply", "3", "Mail.ReadWrite"],
    ["mail.editDraft", "3", "Mail.ReadWrite"], ["mail.send", "1", "Mail.Send"],
  ]) {
    const row = rights.find(item => item.id === id);
    assert.equal(row.revision, revision);
    assert.deepEqual(row.scopes, [scope]);
    assert.equal(row.requiresAny, undefined);
    assert.equal(row.requiresRights, undefined);
  }
});

test("program options describe exactly what the reviewed runtime can use with each opt-in", () => {
  const { programs } = releasePolicy();
  assert.equal(release.allowedPrograms({ rights: release.rights }).size, 0);
  for (const right of [programRight, ...release.programRights]) {
    const supported = [...release.allowedPrograms({ rights: [...release.rights, right] })].sort();
    assert.ok(supported.length > 0 && !supported.includes("search.permitted"));
    assert.deepEqual(programs.find(row => row.id === right.id)?.reads, supported);
  }
});

test("public output reproduces offline across environments and rejects connection options", () => {
  const policy = releasePolicy();
  const synthetic = "never-emit-synthetic-input";
  const env = { LANG: "ja_JP.UTF-8", TZ: "Asia/Tokyo", BROKER_POLICY: synthetic, ISSUER: synthetic,
    ENTRA_CLIENT_ID: synthetic, PROGRAMS_VERIFIED: synthetic };
  for (const [args, environment] of [[[], {}], [["--json"], env], [["--markdown"], env]]) {
    const output = run(args, environment);
    assert.equal(output.status, 0, output.stderr);
    assert.equal(output.stderr, "");
    assert.equal(output.stdout, args[0] === "--markdown" ? markdown(policy) : JSON.stringify(policy) + "\n");
    assert.ok(!output.stdout.includes(synthetic));
    assert.doesNotMatch(output.stdout, /@|https?:\/\/|Bearer |[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}/i);
    assert.ok(output.stdout.includes(policy.policyFingerprint));
  }
  const bad = run(["--tenant", synthetic], env);
  assert.equal(bad.status, 2);
  assert.equal(bad.stdout, "");
  assert.ok(!bad.stderr.includes(synthetic));
});
