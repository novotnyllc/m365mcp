import assert from "node:assert/strict";
import test from "node:test";
import { rights } from "@m365mcp/graph/src/mail.ts";
import { extraReads } from "@m365mcp/graph/src/registry.ts";
import { searchOperation } from "@m365mcp/graph/src/search.ts";
import type { GraphGrant } from "@m365mcp/graph/src/transport.ts";
import { bridge, program } from "../src/bridge.ts";
import { canRun, programRight } from "../src/program-policy.ts";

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
  let calls = 0;
  for (const op of [spec.op, "meetings.recordings.list", "files.drives.list", "unknown"]) {
    assert.equal(program.safeParse({ ...input, reads: [op] }).success, false);
    assert.equal(program.safeParse({ ...input, reads: [...input.reads, op] }).success, false);
    const controller = new AbortController();
    const guest = bridge(grant, {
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
