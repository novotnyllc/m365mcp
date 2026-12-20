import assert from "node:assert/strict";
import test from "node:test";
import { rights } from "@m365mcp/graph/src/mail.ts";
import { extraReads } from "@m365mcp/graph/src/registry.ts";
import { searchCandidate, searchOperation } from "@m365mcp/graph/src/search.ts";
import type { GraphGrant } from "@m365mcp/graph/src/transport.ts";
import { createWorkloadDiscovery, discoveryOption } from "../src/discovery.ts";
import { bridge, program } from "../src/bridge.ts";
import { canRun, programAccess, programRight, programSupported } from "../src/program-policy.ts";

test("mail programs cannot declare or invoke cross-search, even with every typed read selected", async () => {
  const grant: GraphGrant = {
    identity: { tid: "tenant", oid: "subject" }, clientId: "client", lineage: "lineage",
    rev: "revision", generation: 1, revision: 1, policyVersion: "policy",
    rights: [...rights, programRight, ...extraReads.map(r => r.right)],
    recheck() {},
    async dispatch() { throw Error("unexpected dispatch"); },
  };
  assert.equal(canRun(grant), true);
  const spec = searchOperation(grant, extraReads);
  assert.ok(spec);
  assert.equal(Object.hasOwn(spec, "js"), false);
  const input = { rev: grant.rev, code: "return {data:1}", reads: ["mail.search"] };
  assert.equal(program.safeParse(input).success, true);
  const allowed = programAccess(extraReads.filter(programSupported), extraReads)(grant);
  let calls = 0;
  for (const op of [spec.op, "meetings.recordings.list", "files.drives.list", "unknown"]) {
    for (const reads of [[op], [...input.reads, op]]) {
      const parsed = program.safeParse({ ...input, reads });
      if (op === spec.op || op === "unknown") assert.equal(parsed.success, false);
      assert.equal(parsed.success && parsed.data.reads.every(id => allowed.has(id)), false);
    }
    const controller = new AbortController();
    const guest = bridge(grant, {
      pageExpiry: () => Infinity,
      async read() {
        calls++;
        return { items: [{ title: "hidden" }], complete: true };
      },
    }, input.reads, controller, Date.now() + 5_000);
    await assert.rejects(guest.read(JSON.stringify({ op, args: spec.example })), { message: "unavailable" });
    assert.equal(controller.signal.aborted, true);
    assert.throws(() => guest.result('{"data":"hidden"}'), { message: "unavailable" });
  }
  assert.equal(calls, 0);
});

test("candidate discovery fits all locales and excludes inactive native and location choices", async () => {
  const all = [rights[0], ...extraReads.map(c => c.right)];
  const selected = {
    identity: { tid: "tenant", oid: "subject", name: "Name" }, clientId: "client", lineage: "lineage",
    rev: "x".repeat(43), generation: 1, revision: 1, policyVersion: "policy", profileId: "profile",
    rights: all, eligible: all.map(right => ({ ...right, status: "on" as const })),
    recheck() {},
    dispatch() { throw Error("unexpected dispatch"); },
    approvalLink() { throw Error("unexpected approval"); },
  };
  const store = {
    async put() { throw Error("unexpected cursor"); },
    async get() { throw Error("unexpected lookup"); },
  };
  const options = extraReads.map(discoveryOption);
  const review = createWorkloadDiscovery(options, grant => searchCandidate.operation(grant, extraReads));
  const active = createWorkloadDiscovery(options, grant => searchOperation(grant, extraReads));
  const op = "search.permitted";
  const hidden = /files\.drive\.root\.search|sharepoint\.sites\.search|onenote\.(me|groups|sites)\.pages|trimmed NFKC|keyword|direct membership|Accessible page titles|JavaScript/;
  const limited = { ...selected, rights: [rights[0]],
    eligible: all.map(right => ({ ...right, status: right === rights[0] ? "on" as const : "off" as const })) };
  for (const [locale, task] of [["en", "Search across sources"], ["es", "Buscar en varias fuentes"], ["ja", "横断検索"]]) {
    const summary = await review.discover(selected, { locale, task }, store);
    const detail = await review.discover(selected, { locale, op }, store);
    for (const text of [summary, detail]) {
      assert.match(text, /files\.drive\.root\.search:native:name/);
      assert.match(text, /sharepoint\.sites\.search:native:displayName/);
      assert.match(text, /onenote\.me\.pages:scan:title/);
      assert.doesNotMatch(text, /JavaScript/);
    }
    assert.ok(Buffer.byteLength(summary) <= 3440);
    assert.ok(Buffer.byteLength(detail) <= 11632);
    assert.doesNotMatch(await active.discover(selected, { locale, op }, store), hidden);
    const mailOnly = await review.discover(limited, { locale, op }, store);
    assert.doesNotMatch(mailOnly, hidden);
    assert.doesNotMatch(mailOnly, /NFKC|Single reads|Excel|drive|site check/);
  }
});
