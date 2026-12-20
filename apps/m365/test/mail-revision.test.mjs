import assert from "node:assert/strict";
import test from "node:test";
import { rights } from "@m365mcp/graph/src/catalog.ts";
import { setup } from "./effect-fixture.mjs";

const previous = new Map([
  ["mail.read", "1"], ["mail.move", "1"], ["mail.createDraft", "2"],
  ["mail.createReply", "2"], ["mail.editDraft", "2"],
]);

test("mail contract activation retires obsolete choices and rollback cannot restore them", async t => {
  const { f, calls, connect, restart } = setup(t);
  // Keep every other property identical to isolate the effect of revision drift.
  const prior = rights.map(r => previous.has(r.id) ? { ...r, revision: previous.get(r.id) } : r);
  function activate(contracts) {
    f.options.rights = contracts;
    restart();
  }
  async function inspect(access) {
    let active;
    f.options.handle = async (_, grant) => {
      active = grant;
      return new Response(null);
    };
    assert.equal((await f.call(access)).status, 200);
    return active;
  }

  activate(prior);
  const narrow = await f.connect(["mail.read"]);
  const original = await inspect(narrow.access_token);
  assert.equal(original.rights[0].revision, "1");
  const mixed = await connect([...previous.keys(), "mail.send"]);
  assert.equal(mixed.grant.rights.length, previous.size + 1);
  activate(rights);
  assert.equal((await f.call(narrow.access_token)).status, 401);
  assert.equal((await f.refresh(narrow.refresh_token)).status, 400);
  assert.throws(() => original.recheck());
  assert.throws(() => mixed.grant.recheck());
  const reduced = await inspect(mixed.access);
  assert.deepEqual(reduced.rights.map(r => r.id), ["mail.send"]);
  assert.notEqual(reduced.rev, mixed.grant.rev);
  const fresh = await f.connect(["mail.read"]);
  assert.equal((await inspect(fresh.access_token)).rights[0].revision, "2");

  activate(prior);
  assert.equal((await f.call(narrow.access_token)).status, 401);
  assert.equal((await f.call(fresh.access_token)).status, 401);
  assert.deepEqual((await inspect(mixed.access)).rights.map(r => r.id), ["mail.send"]);
  assert.equal((await f.refresh(fresh.refresh_token)).status, 400);
  activate(rights);
  assert.equal((await f.call(fresh.access_token)).status, 401);
  assert.deepEqual((await inspect(mixed.access)).rights.map(r => r.id), ["mail.send"]);
  assert.equal(calls.length, 0);
});
