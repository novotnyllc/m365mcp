import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { mailDeltaLink, mailDeltaSpecs, mailNextLink, validateMailDelta } from "../../src/mail-delta.ts";
import { reads } from "../../src/reads/mail.ts";
import { mailDeltaReads } from "../../src/reads/mail-delta.ts";
import { evidenceReads, extraReads } from "../../src/registry.ts";
import { referencePattern } from "../../src/references.ts";
import { MailReader, pageExpiry, type CursorStore, type GraphGrant } from "../../src/transport.ts";

const contracts = [...reads, ...mailDeltaReads];
const folder = { id: "ORIGINAL=", displayName: "Inbox", wellKnownName: "inbox", isHidden: false,
  childFolderCount: 1, unreadItemCount: 1, totalItemCount: 2 };
const root = "https://graph.microsoft.com/v1.0/me/";
const instant = "2026-05-01T12:00:00Z";
const cases = [
  ["mail.folders.delta", "mailFolders/delta", "id,displayName,parentFolderId",
    { displayName: "Archive", parentFolderId: "PARENT=" }],
  ["mail.messages.delta", "mailFolders/ORIGINAL%3D/messages/delta", "id,parentFolderId,subject,isRead,isDraft",
    { subject: "Test", parentFolderId: folder.id, isRead: true, isDraft: false }],
  ["mail.notes.delta", "notes/delta", "id,subject,lastModifiedDateTime",
    { subject: "Test", lastModifiedDateTime: instant }],
] as const;

function setup(t: TestContext) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const store = new Map<string, string>();
  const cursors: CursorStore = {
    async get(_, key) { return store.get(key); },
    async put(_, value, _until, check) {
      check();
      const key = crypto.randomUUID();
      store.set(key, value);
      return key;
    },
  };
  const calls: Request[] = [];
  const queue: unknown[] = [];
  const grant: GraphGrant = {
    identity: { tid: "tenant", oid: "member" }, clientId: "client", lineage: "current",
    revision: 1, generation: 1, rev: "rev", policyVersion: "one", rights: contracts.map(c => c.right),
    recheck() {},
    async dispatch(_, prepare) { return prepare("synthetic")(); },
  };
  const reader = new MailReader(() => cursors, {
    exec(query, ...args) { return db.prepare(query).all(...args); },
  }, contracts);
  t.mock.method(globalThis, "fetch", async (req: Request) => {
    calls.push(req);
    assert.equal(req.method, "GET");
    assert.equal(req.body, null);
    assert.ok(queue.length > 0);
    return Response.json(queue.shift());
  });
  async function pick(id = folder.id) {
    queue.push({ value: [{ ...folder, id }] }, { ...folder, id });
    const listing = await reader.read(grant, "mail.folders.targets", {});
    const target = listing.items[0]!.id;
    const verified = await reader.read(grant, "mail.folders.get", { folderId: target });
    return { target, folderId: verified.items[0]!.id, expiry: pageExpiry(listing) };
  }
  return { reader, grant, calls, queue, store, pick };
}

for (const [op, path, fields, active] of cases) {
  test(op + " follows only server continuations and correlates removal within one account-bound series", async t => {
    const { grant, calls, queue, reader, pick } = setup(t);
    const selected = op === "mail.messages.delta" ? await pick() : undefined;
    const args = op === "mail.folders.delta" ? {} : selected ? { folderId: selected.folderId, limit: 4 } : { limit: 4 };
    const next = root + path + "?$skiptoken=SECRET%2B1%3D";
    const delta = root + path + "?%24deltatoken=SECRET%2F2%3D";
    const value = [{ id: "ITEM=", ...active, body: "PRIVATE" }];
    queue.push({ value, "@odata.nextLink": next });
    const first = await reader.read(grant, op, args);
    const url = new URL(calls.at(-1)!.url);
    assert.equal(url.pathname, "/v1.0/me/" + path);
    assert.deepEqual(Object.fromEntries(url.searchParams),
      op === "mail.folders.delta" ? { $select: fields } : { $select: fields, $top: "4" });
    assert.ok(first.cursor && !first.complete && !first.deltaCursor);
    const marker = String(first.items[0]!.marker);
    assert.match(marker, /^change_[\w-]{43}$/);
    assert.doesNotMatch(marker, referencePattern);
    assert.equal(first.items[0]!.removed, false);
    if (selected) assert.ok(pageExpiry(first) <= selected.expiry);
    const count = calls.length;
    for (const change of [{ identity: { ...grant.identity, oid: "other" } }, { revision: 2 }, { lineage: "stale" }]) {
      await assert.rejects(reader.read({ ...grant, ...change }, op, args, first.cursor));
    }
    assert.equal(calls.length, count);
    queue.push({ value, "@odata.deltaLink": delta });
    const last = await reader.read(grant, op, args, first.cursor);
    assert.equal(calls.at(-1)!.url, next);
    assert.ok(last.deltaCursor && last.complete && !last.cursor);
    assert.equal(last.items[0]!.marker, marker);
    queue.push({ value: [{ id: "ITEM=", "@removed": { reason: "deleted" } }], "@odata.deltaLink": delta });
    const change = await reader.read(grant, op, args, last.deltaCursor);
    assert.equal(calls.at(-1)!.url, delta);
    assert.equal(change.items[0]!.marker, marker);
    assert.equal(change.items[0]!.removed, true);
    assert.equal(pageExpiry(change), pageExpiry(first));
    assert.doesNotMatch(JSON.stringify([first, last, change]), /ORIGINAL|PARENT|ITEM|PRIVATE|SECRET|graph.microsoft/);
    for (const req of calls.slice(-3)) assert.equal(req.headers.get("prefer"),
      op === "mail.folders.delta" ? "odata.maxpagesize=10" : null);
    queue.push({ value, "@odata.deltaLink": delta });
    const reset = await reader.read(grant, op, args);
    assert.notEqual(reset.items[0]!.marker, marker);
  });
}

test("message changes require a verified matching folder on every page", async t => {
  const { grant, calls, queue, reader, pick } = setup(t);
  const first = await pick();
  const second = await pick("OTHER=");
  const [op, path, , row] = cases[1];
  const count = calls.length;
  for (const folderId of [folder.id, first.target, "change_" + "A".repeat(43)]) {
    await assert.rejects(reader.read(grant, op, { folderId }));
  }
  assert.equal(calls.length, count);
  const args = { folderId: first.folderId };
  const delta = { "@odata.deltaLink": root + path + "?$deltatoken=PAGE" };
  queue.push({ value: [], ...delta });
  const cursor = (await reader.read(grant, op, args)).deltaCursor;
  assert.ok(cursor);
  await assert.rejects(reader.read(grant, op, { folderId: second.folderId }, cursor));
  assert.equal(calls.length, count + 1);
  for (const bad of [
    { id: "ITEM=", ...row, parentFolderId: "OTHER=" },
    { id: "ITEM=", ...row, "@odata.type": "#microsoft.graph.note" },
    { id: "ITEM=", "@removed": { reason: "changed" } },
    { id: "ITEM=", "@removed": { reason: "deleted" }, ...row },
    { id: "ITEM=", "@removed": null },
    { ...row },
  ]) {
    queue.push({ value: [bad], ...delta });
    await assert.rejects(reader.read(grant, op, args, cursor), { code: "provider_error" });
  }
});

test("mail continuation rejects drift, ambiguous rounds, overlapping keys and malformed tokens", async t => {
  const { grant, reader, queue, store } = setup(t);
  const [op, path] = cases[0];
  const url = new URL(root + path);
  const delta = url.href + "?$deltatoken=NEXT";
  const next = url.href + "?$skiptoken=NEXT";
  for (const invalid of [delta.replace("v1.0", "beta"), delta.replace("/me/", "/users/alias/"),
    delta.replace("graph.microsoft.com", "example.com"), delta.replace("/me/", "/bad/../me/"),
    delta.replace("mailFolders", "notes"), delta.replace("delta?", "delta()?"), next,
    delta + "&$deltatoken=NEXT", delta + "&$top=1", delta + "#ignored", delta + "%0A", delta + "\n"]) {
    assert.throws(() => mailDeltaLink(invalid, url, "provider_error"));
  }
  assert.throws(() => mailNextLink(delta, url, "invalid_cursor"), { code: "invalid_cursor" });
  for (const links of [{}, { "@odata.deltaLink": delta, "@odata.nextLink": next }, { "@odata.deltaLink": next }]) {
    queue.push({ value: [], ...links });
    await assert.rejects(reader.read(grant, op, {}), { code: "provider_error" });
  }
  assert.equal(store.size, 0);
  for (const spec of mailDeltaSpecs()) {
    const base = { ...spec, label: { en: "A", es: "A", ja: "A" }, source: "Outlook", example: {}, description: "A", terms: "a" };
    validateMailDelta(base);
    assert.throws(() => validateMailDelta({ ...base, version: "beta" }));
    assert.throws(() => validateMailDelta({ ...base, fields: { ...spec.fields, body: "string" } }));
  }
});

test("the catalog admits only the three reviewed temporary change feeds", () => {
  assert.equal(mailDeltaReads.length, 3);
  for (const read of mailDeltaReads) {
    assert.ok(evidenceReads.includes(read));
    assert.equal(extraReads.find(registered => registered.right.id === read.right.id), read);
  }
});
