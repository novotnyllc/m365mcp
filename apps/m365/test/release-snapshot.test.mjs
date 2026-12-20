import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { readFileSync } from "node:fs";
import test from "node:test";
import { fileURLToPath } from "node:url";
import { delegatedScopes, rights as mailRights } from "@m365mcp/graph/src/catalog.ts";
import { mailTransportRevision } from "@m365mcp/graph/src/mail-effects.ts";
import { transportRevision } from "@m365mcp/graph/src/transport.ts";
import { diff, generate } from "../scripts/release-snapshot.mjs";
import { releasePins } from "../src/release-pins.ts";
import { release } from "../src/release-selection.ts";
import { candidateFor, fingerprint, pinnedRelease, snapshot } from "../src/release-snapshot.ts";

const narrow = { reads: [], changes: [], programReads: [], removal: false, search: false };
const script = fileURLToPath(new URL("../scripts/release-snapshot.mjs", import.meta.url));
const source = readFileSync(new URL("../src/release-pins.ts", import.meta.url), "utf8");

test("the installer and expanded entry point reproduce only reviewed rights and transports", () => {
  assert.deepEqual(release.reads.map(r => r.right.id), releasePins.reads.map(([id]) => id));
  assert.deepEqual(release.changes.map(r => r.change.right.id), releasePins.changes.map(([id]) => id));
  assert.deepEqual(release.programReads.map(r => r.right.id), releasePins.programReads);
  assert.equal(transportRevision, releasePins.readTransport);
  for (const [id, revision, , , transport] of releasePins.mail) {
    assert.equal(transport, id === "mail.read" ? revision : fingerprint(mailTransportRevision(id)));
  }
  for (const [id, revision, limits] of [...releasePins.reads, ...releasePins.changes]) {
    const right = release.rights.find(r => r.id === id);
    assert.equal(right.revision, revision, id);
    assert.ok(limits);
    assert.equal(right.limits, limits, id);
  }
  assert.equal(generate(JSON.stringify(candidateFor(releasePins))), source);
});

test("the cursor revision changes no selected rights, limits, scope or authority", () => {
  const previous = { ...releasePins, readTransport: "1" };
  const { pins } = snapshot(candidateFor(previous));
  assert.deepEqual(diff(previous, pins), [{ field: "readTransport", from: "1", to: "2" }]);
});

test("selection drift fails closed instead of granting a newer revision or falling back silently", () => {
  for (const change of [
    p => p.version++, p => p.reads[0][0] = "unknown", p => p.reads[0][1] += "x", p => p.reads[0][2] = null,
    p => p.reads.pop(), p => p.changes[0][2] += "x", p => p.programs.pop(), p => p.programReads.pop(),
    p => p.mail[1][4] += "x", p => p.reads[0][3].push("new"), p => p.baseScopes.pop(), p => p.programs[0][1] += "x", p => p.removal = null,
    p => p.readTransport += "x", p => p.search += "x", p => p.authority += "x",
  ]) {
    const copy = structuredClone(releasePins);
    change(copy);
    assert.throws(() => pinnedRelease(copy));
  }
});

test("a reviewed narrower snapshot is independently usable without unrelated catalog additions", () => {
  const fallback = pinnedRelease(snapshot(narrow).pins);
  assert.deepEqual(fallback.rights, mailRights);
  assert.deepEqual(fallback.delegatedScopes, delegatedScopes);
  assert.equal(fallback.search, undefined);
  assert.deepEqual(fallback.programRights, []);
  const choice = { ...narrow, reads: ["tasks.todo.lists"] };
  const small = pinnedRelease(snapshot(choice).pins);
  assert.deepEqual(small.rights.map(r => r.id), [...mailRights.map(r => r.id), "tasks.todo.lists"]);
  assert.equal(small.programRights.length, 0);
  assert.ok(!small.rights.some(r => r.id === "tasks.todo.tasks"));
  assert.deepEqual(pinnedRelease(snapshot(narrow).pins).rights, fallback.rights);
  for (const bad of [
    { reads: ["tasks.todo.tasks"] }, { reads: ["files.textDownload"] }, { reads: ["tasks.todo.lists", "tasks.todo.lists"] },
    { programReads: ["tasks.todo.lists"] }, { changes: ["mail.send"] }, { changes: ["mail.folders.markRead"] },
    { removal: true }, { reads: ["*"] }, { scopes: ["Mail.Send"] },
  ]) assert.throws(() => generate(JSON.stringify({ ...narrow, ...bad })));
});

test("review shows scope and transport changes even without an operation revision or scope union change", () => {
  const previous = structuredClone(releasePins);
  const scope = previous.reads[0][3][0];
  previous.changes[0][2] = "old-transport";
  previous.mail[1][4] = "old-mail";
  previous.reads[0][3] = [];
  previous.reads[1][1] = "old-revision";
  previous.readTransport = "old";
  previous.programReads.pop();
  const changes = new Map(diff(previous, releasePins).map(change => [change.field, change]));
  assert.equal(changes.get(previous.reads[0][0]).to.scopes[0], scope);
  assert.equal(changes.get(previous.reads[1][0]).from.revision, "old-revision");
  assert.equal(changes.get(previous.changes[0][0]).from.transport, "old-transport");
  assert.equal(changes.get(previous.mail[1][0]).from.transport, "old-mail");
  assert.equal(changes.get("readTransport").from, "old");
  assert.equal(changes.get("programReads." + releasePins.programReads.at(-1)).from, false);
  const small = snapshot(narrow).pins;
  const delta = diff(small, releasePins);
  assert.deepEqual(delta.find(change => change.field === "delegatedScopes").to, release.delegatedScopes.toSorted());
  assert.equal(delta.find(change => change.field === previous.reads[0][0]).from, null);
});

test("generation is explicit, offline, deterministic and independent of environment and operator identity", () => {
  const run = (args, input) => spawnSync(process.execPath, ["--permission", "--allow-fs-read=" + process.cwd(), script, ...args],
    { input, encoding: "utf8", env: { LANG: "ja_JP.UTF-8", BROKER_POLICY: "sentinel", ENTRA_CLIENT_ID: "sentinel" } });
  const input = run(["--input"]);
  assert.equal(input.status, 0);
  assert.deepEqual(JSON.parse(input.stdout), candidateFor(releasePins));
  assert.equal(run(["--generate"], input.stdout).stdout, source);
  assert.equal(run(["--check"]).status, 0);
  assert.deepEqual(JSON.parse(run(["--diff"], input.stdout).stdout), []);
  const reduced = JSON.parse(run(["--diff"], JSON.stringify(narrow)).stdout);
  assert.ok(reduced.some(row => row.field === "delegatedScopes"));
  assert.ok(reduced.some(row => row.field === "tasks.todo.lists" && row.to === null));
  for (const args of [[], ["--all"], ["--generate", "--all"], ["--generate"], ["--diff"]]) {
    const failure = run(args, '{"reads":["sentinel"],"reads":' + JSON.stringify(narrow).slice(9));
    assert.equal(failure.status, 2);
    assert.equal(failure.stdout, "");
    assert.ok(!failure.stderr.includes("sentinel"));
  }
});
