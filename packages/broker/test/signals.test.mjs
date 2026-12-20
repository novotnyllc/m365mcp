import assert from 'node:assert/strict';
import { test } from 'node:test';
import { fixture, issuer, oid, other, tid } from './flow.mjs';
import { Signals } from '../src/signals.ts';
import { storage } from './storage.mjs';

const day = 86_400_000;
const rows = db => db.sql.exec('SELECT * FROM broker_signals').toArray();

function counts(db, expected) {
  const signals = rows(db);
  assert.equal(signals.length, Object.keys(expected).length);
  for (const row of signals) {
    assert.deepEqual(Object.keys(row), ['slot', 'utc_day', 'reason', 'total']);
    assert.equal(row.utc_day, Math.floor(Date.now() / day));
    assert.ok(Number.isSafeInteger(row.slot));
  }
  assert.deepEqual(Object.fromEntries(signals.map(({ reason, total }) => [reason, total])), expected);
}

test('SF1–3 count synthetic callback, identity and assertion denials without surfacing reasons', async t => {
  const f = fixture(t);
  const callback = f.callback(await f.consent(await f.start()));
  const unbound = await f.broker.fetch(new Request(callback.url));
  assert.equal(unbound.status, 400);
  assert.deepEqual(await unbound.json(), { error: 'invalid_request' });
  assert.equal(f.upstream.calls.length, 0);
  assert.equal((await f.broker.fetch(callback)).status, 200);
  assert.equal((await f.broker.fetch(callback)).status, 400);
  counts(f.db, { callback_binding: 2 });
  assert.equal((await f.choices(undefined, { acct: 1 })).status, 503);
  assert.equal((await f.choices(undefined, { oid: crypto.randomUUID() })).status, 400);
  const delegated = await f.consent(await f.review(['read']));
  assert.equal((await f.broker.fetch(f.callback(delegated, { oid: other }))).status, 503);
  const calls = f.upstream.calls.length;
  f.env.ENTRA_OIDC_SUBJECT = 'worker:sibling';
  f.restart();
  const denied = await f.choices();
  assert.deepEqual(await denied.json(), { error: 'temporarily_unavailable' });
  assert.equal(f.upstream.calls.length, calls);
  counts(f.db, { callback_binding: 2, identity: 3, worker_identity: 1 });
  for (const marker of [oid, tid, other, issuer, 'worker:sibling', 'signed', callback.url]) {
    assert.ok(!JSON.stringify(rows(f.db)).includes(marker));
  }
  for (const path of ['/signals', '/broker_signals', '/metrics']) {
    assert.equal((await f.broker.fetch(new Request(issuer + path))).status, 404);
  }
});

test('SF5 only proven reuse counts and stale credentials never dispatch', async t => {
  const f = fixture(t);
  const code = await f.code();
  const grant = await (await f.exchange(code)).json();
  const badProof = await f.exchange(code, { code_verifier: 'x'.repeat(43) });
  assert.equal(badProof.status, 400);
  counts(f.db, { callback_binding: 1 });
  const replay = await f.exchange(code);
  assert.equal(replay.status, 400);
  assert.deepEqual(await replay.json(), await badProof.json());
  const second = await f.connect();
  const rotated = await (await f.refresh(second.refresh_token)).json();
  assert.equal((await f.refresh(second.refresh_token)).status, 400);
  f.restart();
  let dispatch = 0;
  f.options.handle = async () => { dispatch++; return new Response('private'); };
  assert.equal((await f.call(grant.access_token)).status, 401);
  assert.equal((await f.call(rotated.access_token)).status, 401);
  assert.equal(dispatch, 0);
  counts(f.db, { callback_binding: 1, code_reuse: 1, refresh_reuse: 1, stale: 2 });
});

test('SF8 count a competing replacement when the winning exchange retires its sibling', async t => {
  const f = fixture(t);
  const first = await f.connect();
  const a = await f.code(['read', 'send'], first.access_token);
  const b = await f.code(['read', 'file'], first.access_token);
  assert.equal((await f.exchange(a)).status, 200);
  counts(f.db, { replacement: 1 });
  assert.equal((await f.exchange(b)).status, 400);
  counts(f.db, { replacement: 1, callback_binding: 1 });
});

test('SF6–7 count record authentication failure and admission without exposing details', async t => {
  const f = fixture(t);
  const grant = await f.connect();
  f.db.sql.exec("UPDATE broker_records SET body='private' WHERE kind='family'");
  const failed = await f.call(grant.access_token);
  assert.equal(failed.status, 503);
  assert.deepEqual(await failed.json(), { error: 'temporarily_unavailable' });
  f.db.sql.exec(`WITH RECURSIVE starts(i) AS (SELECT 1 UNION ALL SELECT i+1 FROM starts WHERE i<192)
    INSERT INTO broker_records (id, kind, subject, expires) SELECT i, 'browser', '', ? FROM starts`, Date.now() + 10000);
  assert.equal((await f.start()).status, 400);
  counts(f.db, { decrypt: 1, admission: 1 });
});

test('SF5–7 count Entra failures and a committed renewal once each', async t => {
  const f = fixture(t);
  f.upstream.fields.expires_in = 120;
  const grant = await f.connect();
  f.upstream.status = 503;
  assert.equal((await f.refresh(grant.refresh_token)).status, 503);
  f.upstream.status = 200;
  f.upstream.beforeToken = () => { throw new DOMException('private', 'TimeoutError'); };
  assert.equal((await f.refresh(grant.refresh_token)).status, 503);
  delete f.upstream.beforeToken;
  const rotated = await (await f.refresh(grant.refresh_token)).json();
  assert.ok(rotated.refresh_token);
  f.upstream.fields.scope = 'Send';
  assert.equal((await f.refresh(rotated.refresh_token)).status, 400);
  counts(f.db, { upstream: 1, timeout: 1, renewed: 1, scope: 1 });
});

test('Counter write failure cannot change dispatch, reuse cutoff, challenge or public errors', async t => {
  const f = fixture(t);
  f.upstream.fields.expires_in = 20;
  const grant = await f.connect();
  f.db.sql.exec(`CREATE TRIGGER broken BEFORE INSERT ON broker_signals
    BEGIN SELECT RAISE(ABORT, 'private'); END`);
  let sent = 0;
  f.options.handle = async (_request, grant) => grant.dispatch('read', () => async () => {
    sent++;
    return new Response('released');
  });
  assert.equal(await (await f.call(grant.access_token)).text(), 'released');
  const rotated = await (await f.refresh(grant.refresh_token)).json();
  assert.ok(rotated.access_token);
  const replay = await f.refresh(grant.refresh_token);
  assert.equal(replay.status, 400);
  assert.deepEqual(await replay.json(), { error: 'invalid_grant' });
  assert.equal((await f.call(rotated.access_token)).status, 401);
  assert.equal(sent, 1);
  counts(f.db, {});
});

test('Daily cap survives restart, rejects unknown reasons and prunes at expiry without moving earlier alarms', async t => {
  const db = storage();
  let now = Date.now();
  t.mock.method(Date, 'now', () => now);
  const start = Math.floor(now / day);
  const signals = new Signals(db);
  await db.setAlarm(now + 1);
  signals.count('private.marker');
  for (let i = 0; i < 2000; i++) signals.count('admission');
  await signals.flush();
  assert.equal(await db.getAlarm(), now + 1);
  const next = new Signals(db);
  const writes = db.db.prepare('SELECT total_changes() AS n');
  const initial = writes.get().n;
  next.count('admission');
  await next.flush();
  assert.equal(writes.get().n, initial);
  counts(db, { admission: 1024 });
  await db.deleteAlarm();
  await next.alarm();
  assert.equal(await db.getAlarm(), (start + 7) * day);
  for (let i = 1; i <= 10; i++) {
    now += day;
    next.count('admission');
    await next.flush();
    assert.equal(rows(db).length, Math.min(i + 1, 7));
  }
  now = (start + 17) * day - 1;
  await db.deleteAlarm();
  await next.alarm();
  assert.equal(rows(db).length, 1);
  assert.equal(await db.getAlarm(), now + 1);
  now++;
  await db.deleteAlarm();
  await next.alarm();
  assert.equal(await db.getAlarm(), null);
  counts(db, {});
});
