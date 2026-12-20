import assert from "node:assert/strict";
import { test } from "node:test";
import { opaque } from "@m365mcp/broker/src/clients.ts";
import { Keyring } from "@m365mcp/broker/src/state.ts";
import { storage } from "@m365mcp/broker/test/storage.mjs";
import { cursors } from "../src/cursors.ts";

const grant = {
  identity: { tid: "t", oid: "s" }, clientId: "c", lineage: "l", generation: 1, revision: 2, rev: "r",
  policyVersion: "v", recheck() {},
};

function fixture(t) {
  const { sql, db } = storage();
  t.after(() => db.close());
  const env = {
    ISSUER: "https://example.test", ENTRA_CLIENT_ID: "app",
    BROKER_KEYS: JSON.stringify({ active: "k", keys: { k: opaque() } }),
  };
  return { sql, open: () => cursors(sql, new Keyring(env, "https://graph.microsoft.com")) };
}

test("persist only sealed continuations and reject stale or substituted rows across restarts", async t => {
  const { sql, open } = fixture(t);
  const expires = Date.now() + 600_000;
  const cursor = await open().store(grant, "mail").put("l", "private marker", expires, grant.recheck);
  assert.match(cursor, /^[A-Za-z0-9_-]{43}$/);
  const row = JSON.stringify(sql.exec("SELECT * FROM m365_cursors").one());
  assert.ok(!row.includes("private marker") && !row.includes(cursor));
  const db = open();
  const store = db.store(grant, "mail");
  assert.equal(await store.get("l", cursor), "private marker");
  assert.equal(await store.get("sibling", cursor), undefined);
  assert.equal(await db.store({ ...grant, lineage: "sibling" }, "mail").get("sibling", cursor), undefined);
  for (const foreign of [
    { generation: 2 }, { rev: "s" }, { revision: 3 }, { policyVersion: "w" },
    { clientId: "other" }, { identity: { ...grant.identity, tid: "other" } },
  ]) await assert.rejects(db.store({ ...grant, ...foreign }, "mail").get("l", cursor), /invalid_cursor/);
  await assert.rejects(db.store(grant, "discovery").get("l", cursor), /invalid_cursor/);
  sql.exec("UPDATE m365_cursors SET expires=expires+1");
  await assert.rejects(store.get("l", cursor), /invalid_cursor/);
  db.invalidate("l");
  assert.equal(db.nextExpiry(), null);
  assert.equal(await store.get("l", cursor), undefined);
});

test("expiry at equality, withdrawal before insertion, bounded cursor retention and cleanup", async t => {
  t.mock.timers.enable({ apis: ["Date"], now: 1000 });
  const db = fixture(t).open();
  const store = db.store(grant, "discovery");
  const put = (expires, value = "next") => store.put("l", value, expires, grant.recheck);
  await assert.rejects(put(601001), /invalid_cursor/);
  await assert.rejects(put(2000, "日".repeat(6000)), /too_large/);
  await assert.rejects(store.put("l", "late", 2000, () => { throw Error("withdrawn"); }), /withdrawn/);
  assert.equal(db.nextExpiry(), null);
  const cursor = await put(2000);
  assert.equal(db.nextExpiry(), 2000);
  t.mock.timers.tick(1000);
  assert.equal(await store.get("l", cursor), undefined);
  db.expire(Date.now());
  assert.equal(db.nextExpiry(), null);
  for (let i = 0; i < 128; i++) await put(3000);
  await assert.rejects(put(3000), /throttled/);
});
