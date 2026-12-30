import assert from 'node:assert/strict';
import { test } from 'node:test';
import { digest, opaque } from '../src/clients.ts';
import { Keyring, Vault } from '../src/state.ts';
import { apps, fixture, issuer, location, oid, other, tid } from './flow.mjs';
import { client } from './provider.mjs';

const day = 86_400_000;
function clock(t) {
  let now = Date.now();
  t.mock.method(Date, 'now', () => now);
  return delta => { now += delta; };
}

test('SF3 permits unpinned bootstrap only while there are no invitations', async t => {
  const f = fixture(t);
  const { ENTRA_OIDC, ENTRA_OIDC_ISSUER, ENTRA_OIDC_SUBJECT } = f.env;
  delete f.env.ENTRA_OIDC;
  assert.throws(f.restart);
  f.env.ENTRA_OIDC = ENTRA_OIDC;
  delete f.env.ENTRA_OIDC_ISSUER;
  assert.throws(f.restart);
  delete f.env.ENTRA_OIDC_SUBJECT;
  assert.throws(f.restart);
  const invited = f.tenant.invited;
  f.tenant.invited = [];
  f.restart();
  const response = await f.start();
  assert.equal(response.headers.has('Location'), false);
  assert.equal(f.upstream.calls.length, 0);
  f.env.ENTRA_OIDC_ISSUER = ENTRA_OIDC_ISSUER;
  assert.throws(f.restart);
  f.tenant.invited = invited;
  f.env.ENTRA_OIDC_SUBJECT = ENTRA_OIDC_SUBJECT + ':preview:id';
  assert.throws(f.restart);
  f.env.ENTRA_OIDC_SUBJECT = ENTRA_OIDC_SUBJECT;
  f.restart();
  await f.connect();
});

test('SF5 single-use refresh, client and resource binding, proven replay and restart', async t => {
  const f = fixture(t);
  const first = await f.connect();
  for (const params of [{ client_id: 'different' }, { resource: '' }, { scope: 'broader' }]) {
    assert.equal((await f.refresh(first.refresh_token, params)).status, 400);
  }
  f.db.sql.exec("CREATE TABLE rotation(counter INTEGER); INSERT INTO rotation VALUES (0)");
  f.db.sql.exec(`CREATE TRIGGER count_rotation AFTER INSERT ON broker_tokens
    WHEN new.kind='refresh' BEGIN UPDATE rotation SET counter=counter+1; END`);
  const results = await Promise.all([f.refresh(first.refresh_token), f.refresh(first.refresh_token)]);
  assert.equal(f.db.sql.exec('SELECT counter FROM rotation').one().counter, 1);
  // Proven replay can revoke even the winner before its response is released.
  assert.ok(results.filter(r => r.ok).length <= 1);
  assert.ok(results.every(r => r.status === 400 || r.status === 200));
  f.restart();
  assert.equal((await f.call(first.access_token)).status, 401);
  assert.deepEqual(f.db.sql.exec('SELECT kind FROM broker_tokens ORDER BY kind').map(row => row.kind), ['redeemed', 'spent']);
});

test('SF5 code, browser, earlier upstream, access, idle and absolute expiry at equality without cleanup', async t => {
  const advance = clock(t);
  const f = fixture(t);
  const browser = await f.start();
  advance(600_000);
  assert.equal((await f.broker.fetch(f.callback(browser))).status, 400);
  const code = await f.code();
  advance(60_000);
  assert.equal((await f.exchange(code)).status, 400);
  f.upstream.fields.expires_in = 100;
  const short = await f.connect();
  assert.equal(short.expires_in, 100);
  advance(100_000);
  assert.equal((await f.call(short.access_token)).status, 401);
  f.upstream.fields.expires_in = 3600;
  const renewed = await (await f.refresh(short.refresh_token)).json();
  assert.equal(renewed.expires_in, 900);
  advance(900_000);
  assert.equal((await f.call(renewed.access_token)).status, 401);
  advance(30 * day - 900_000);
  assert.equal((await f.refresh(renewed.refresh_token)).status, 400);
  let current = await f.connect();
  for (let i = 0; i < 4; i++) {
    advance(20 * day);
    const response = await f.refresh(current.refresh_token);
    assert.equal(response.status, 200);
    current = await response.json();
  }
  advance(10 * day);
  assert.equal((await f.refresh(current.refresh_token)).status, 400);
  await f.broker.alarm();
  assert.equal(f.db.sql.exec('SELECT * FROM broker_tokens').length, 0);
  assert.equal(f.db.sql.exec('SELECT * FROM broker_records').length, 0);
});

test('SF5 revoke access or refresh independently of token hint. Unknown is indistinguishable', async t => {
  const f = fixture(t);
  for (const field of ['access_token', 'refresh_token']) {
    const grant = await f.connect();
    assert.equal((await f.revoke(grant[field], 'other')).status, 200);
    assert.equal((await f.call(grant.access_token)).status, 200);
    for (const token of [grant[field], grant[field], opaque()]) {
      const response = await f.revoke(token);
      assert.equal(response.status, 200);
      assert.equal(await response.text(), '');
    }
    f.restart();
    assert.equal((await f.call(grant.access_token)).status, 401);
    assert.equal((await f.refresh(grant.refresh_token)).status, 400);
  }
});

test('SF6 seal credentials and identity, reject swapped rows, rotate key, keep one profile per invitation', async t => {
  const f = fixture(t);
  f.upstream.fields.access_token = 'synthetic-upstream';
  const first = await f.connect();
  const second = await f.connect('files');
  const a = await (await f.call(first.access_token)).json();
  const b = await (await f.call(second.access_token)).json();
  assert.equal(a.profile, b.profile);
  assert.notEqual(a.lineage, b.lineage);
  assert.notDeepEqual(a.scopes, b.scopes);
  const rows = f.db.sql.exec("SELECT * FROM broker_records WHERE kind='family'").toArray();
  assert.equal(rows.length, 2);
  const stored = JSON.stringify([rows, f.db.sql.exec('SELECT * FROM broker_tokens').toArray()]);
  for (const forbidden of [first.access_token, first.refresh_token, 'synthetic-upstream', '<signed>', 'Mail.Read', tid]) {
    assert.ok(!stored.includes(forbidden));
  }
  const [left, right] = rows;
  f.db.sql.exec('UPDATE broker_records SET body=? WHERE id=?', right.body, left.id);
  const swapped = await f.call(left.id === a.lineage ? first.access_token : second.access_token);
  assert.equal(swapped.status, 503);
  f.db.sql.exec('UPDATE broker_records SET body=? WHERE id=?', left.body, left.id);
  const keys = { ...JSON.parse(f.env.BROKER_KEYS).keys, b: opaque() };
  f.env.BROKER_KEYS = JSON.stringify({ active: 'b', keys });
  f.restart();
  f.env.BROKER_KEYS = JSON.stringify({ active: 'b', keys: { b: keys.b } });
  f.restart();
  assert.deepEqual(await (await f.call(first.access_token)).json(), a);
  const ring = new Keyring(f.env, f.options.audience);
  const sealed = ring.seal(['cursor', a.lineage], { target: 1 });
  assert.deepEqual(ring.open(['cursor', a.lineage], sealed), { target: 1 });
  assert.throws(() => ring.open(['cursor', b.lineage], sealed));
  assert.throws(() => new Keyring(f.env, 'https://other.example').open(['cursor', a.lineage], sealed));
});

test('SF5 invitation cutoff revokes all affected grants and pending codes even after rollback', async t => {
  const f = fixture(t);
  const first = await f.connect();
  const second = await f.connect();
  const code = await f.code();
  const consent = await f.choices();
  const before = await (await f.call(first.access_token)).json();
  const saved = f.tenant.invited;
  f.tenant.invited = [other];
  f.restart();
  f.tenant.invited = saved;
  f.restart();
  assert.equal((await f.exchange(code)).status, 400);
  assert.equal((await f.consent(consent, 'read')).status, 400);
  assert.equal((await f.call(first.access_token)).status, 401);
  assert.equal((await f.call(second.access_token)).status, 401);
  const fresh = await f.connect();
  assert.notEqual((await (await f.call(fresh.access_token)).json()).profile, before.profile);
});

test('SF5 concurrent renewal is serialized and revoked reads never dispatch or release', async t => {
  const f = fixture(t);
  f.upstream.fields.expires_in = 20;
  const grant = await f.connect();
  let sent = 0;
  const started = Promise.withResolvers();
  const release = Promise.withResolvers();
  f.upstream.beforeToken = () => { started.resolve(); return release.promise; };
  f.options.handle = async (_request, context) => context.dispatch(() => async () => {
    sent++;
    return new Response('sensitive');
  });
  const pending = [f.call(grant.access_token), f.call(grant.access_token)];
  await started.promise;
  assert.equal((await f.revoke(grant.access_token)).status, 200);
  release.resolve();
  const results = await Promise.all(pending);
  assert.equal(sent, 0);
  assert.equal(f.upstream.calls.filter(call => call.get('grant_type') === 'refresh_token').length, 1);
  for (const result of results) {
    assert.equal(result.status, 401);
    assert.doesNotMatch(await result.text(), /sensitive/);
  }
});

test('SF5 transient outage does not retire a grant, verified membership or minimum scope loss does', async t => {
  const f = fixture(t);
  f.upstream.fields.expires_in = 700;
  const grant = await f.connect('send');
  f.upstream.status = 500;
  assert.equal((await f.refresh(grant.refresh_token)).status, 503);
  assert.equal((await f.call(grant.access_token)).status, 200);
  f.upstream.status = 200;
  f.upstream.fields.scope = 'Mail.Read';
  assert.equal((await f.refresh(grant.refresh_token)).status, 400);
  assert.equal((await f.call(grant.access_token)).status, 401);
  delete f.upstream.fields.scope;
  const next = await f.connect();
  f.upstream.overrides = { acct: 1 };
  assert.equal((await f.refresh(next.refresh_token)).status, 400);
  assert.equal((await f.call(next.access_token)).status, 401);
});

test('SF5 no delegated refresh starts if revoked during assertion retrieval', async t => {
  const f = fixture(t);
  f.upstream.fields.expires_in = 700;
  const first = await f.connect();
  const waiting = Promise.withResolvers();
  const release = Promise.withResolvers();
  const get = f.upstream.assertion.getToken;
  f.upstream.assertion.getToken = async () => {
    waiting.resolve();
    await release.promise;
    return get();
  };
  const pending = f.refresh(first.refresh_token);
  await waiting.promise;
  await f.revoke(first.access_token);
  release.resolve();
  assert.ok((await pending).status >= 400);
  assert.equal(f.upstream.calls.filter(c => c.get('grant_type') === 'refresh_token').length, 0);
});

test('SF5 suppress rotated token response after revocation during alarm scheduling', async t => {
  const f = fixture(t);
  const grant = await f.connect();
  const previous = f.db.getAlarm;
  const started = Promise.withResolvers();
  const release = Promise.withResolvers();
  f.db.getAlarm = async () => {
    started.resolve();
    await release.promise;
    return previous();
  };
  const pending = f.refresh(grant.refresh_token);
  await started.promise;
  f.db.getAlarm = previous;
  await f.revoke(grant.access_token);
  release.resolve();
  const result = await pending;
  assert.equal(result.status, 400);
  assert.doesNotMatch(await result.text(), /access_token|refresh_token/);
});

test('SF5 replay of a spent refresh or redeemed code cannot revoke another connection', async t => {
  const f = fixture(t);
  const code = await f.code();
  const original = await (await f.exchange(code)).json();
  const rotated = await (await f.refresh(original.refresh_token)).json();
  const independent = await f.connect('send');
  f.restart();
  assert.equal((await f.refresh(original.refresh_token)).status, 400);
  assert.equal((await f.exchange(code)).status, 400);
  assert.equal((await f.call(rotated.access_token)).status, 401);
  assert.deepEqual((await (await f.call(independent.access_token)).json()).scopes, ['Mail.Read', 'Files.Read', 'Mail.Send']);
});

test('SF5 retirement unlinks replay markers, preserves original cutoffs and schedules cleanup at equality', async t => {
  const advance = clock(t);
  const f = fixture(t);
  const start = Date.now();
  const code = await f.code();
  const prior = await (await f.exchange(code)).json();
  const before = await (await f.call(prior.access_token)).json();
  const rotated = await (await f.refresh(prior.refresh_token)).json();
  advance(2_000);
  const separate = await f.connect('files');
  const markers = () => f.db.sql.exec('SELECT * FROM broker_tokens ORDER BY expires, kind').toArray();
  f.tenant.invited = [];
  f.restart();
  assert.equal(f.db.sql.exec('SELECT * FROM broker_records').length, 0);
  assert.equal(f.db.sql.exec('SELECT * FROM broker_profiles').length, 0);
  const retained = markers();
  assert.deepEqual(retained.map(row => row.kind), ['redeemed', 'spent', 'redeemed']);
  assert.deepEqual(retained.map(row => row.expires), [start + 90 * day, start + 90 * day, start + 90 * day + 2_000]);
  assert.ok(retained.every(row => row.lineage === ''));
  for (const value of [tid, before.profile, before.lineage, code, prior.refresh_token, rotated.refresh_token]) {
    assert.ok(!JSON.stringify(retained).includes(value));
  }
  const alarm = async () => {
    await f.db.deleteAlarm();
    await f.broker.alarm();
    return f.db.getAlarm();
  };
  const cutoff = start + 90 * day;
  // The sign-in timeline has its own, earlier cleanup.
  f.db.sql.exec('DELETE FROM broker_attempts');
  assert.equal(await alarm(), cutoff);
  advance(cutoff - Date.now() - 1);
  assert.equal(await alarm(), cutoff);
  assert.deepEqual(markers(), retained);
  advance(1);
  assert.equal(await alarm(), cutoff + 2_000);
  assert.deepEqual(markers(), retained.slice(-1));
  advance(2_000);
  assert.equal(await alarm(), null);
  assert.deepEqual(markers(), []);
  f.tenant.invited = [oid];
  f.restart();
  const fresh = await f.connect();
  assert.equal((await f.exchange(code)).status, 400);
  assert.equal((await f.refresh(prior.refresh_token)).status, 400);
  assert.equal((await f.refresh(separate.refresh_token)).status, 400);
  assert.equal((await f.call(fresh.access_token)).status, 200);
});

test('SF5 policy updates keep a level that is still offered and never revive one that was withdrawn', async t => {
  const f = fixture(t);
  const read = await f.connect();
  const send = await f.connect('send');
  const before = await (await f.call(read.access_token)).json();
  f.policy.version = 'new-deployment';
  f.tenant.scopes = ['Mail.Read'];
  f.restart();
  f.tenant.scopes = ['Mail.Read', 'Files.Read', 'Mail.Send'];
  f.restart();
  assert.equal((await f.call(send.access_token)).status, 401);
  assert.equal((await f.refresh(send.refresh_token)).status, 400);
  const rotated = await (await f.refresh(read.refresh_token)).json();
  assert.deepEqual(await (await f.call(rotated.access_token)).json(), before);
});

test('switching to membership-only invitations preserves a saved choice through restart and refresh', async t => {
  const f = fixture(t);
  f.upstream.fields.expires_in = 700;
  f.tenant.scopes = ['Mail.Read'];
  f.restart();
  const read = await f.connect();
  const before = await (await f.call(read.access_token)).json();
  f.options.invitationOnly = true;
  f.restart();
  await f.connect('send');
  assert.deepEqual(await (await f.call(read.access_token)).json(), before);
  delete f.tenant.scopes;
  f.restart();
  const rotated = await (await f.refresh(read.refresh_token)).json();
  const renewal = f.upstream.calls.at(-1);
  assert.equal(renewal.get('grant_type'), 'refresh_token');
  assert.equal(renewal.get('client_id'), apps.read);
  assert.deepEqual(renewal.get('scope').split(' ').sort(), [f.options.audience + '/Mail.Read', 'offline_access', 'openid', 'profile']);
  assert.deepEqual(await (await f.call(rotated.access_token)).json(), before);
});

test('SF5 a new credential format retires earlier credentials, codes and browser state once', async t => {
  const f = fixture(t);
  const legacy = await f.connect();
  const code = await f.code();
  const page = await f.choices();
  f.db.sql.exec('UPDATE broker_policy SET version=?', opaque());
  f.restart();
  assert.equal(f.db.sql.exec('SELECT * FROM broker_records').length, 0);
  assert.deepEqual(f.db.sql.exec('SELECT kind,lineage FROM broker_tokens').map(r => [r.kind, r.lineage]), [['redeemed', '']]);
  assert.equal((await f.call(legacy.access_token)).status, 401);
  assert.equal((await f.refresh(legacy.refresh_token)).status, 400);
  assert.equal((await f.exchange(code)).status, 400);
  assert.equal((await f.consent(page, 'send')).status, 400);
  const fresh = await f.connect();
  f.restart();
  assert.equal((await f.call(fresh.access_token)).status, 200);
  assert.equal((await f.call(legacy.access_token)).status, 401);
});

test('SF5 reject old policy shapes, unknown scopes, unusable tenants and ambiguous levels before any cleanup', async t => {
  const f = fixture(t);
  const pair = await f.connect();
  const tenant = f.tenant;
  for (const change of [
    { approved: [], reviewed: [], rights: [] }, { scopes: ['Mail.Read', 'openid'] }, { scopes: ['.default'] },
    { scopes: ['Mail.Read', 'Mail.Read'] }, { scopes: ['mail.read'] }, { scopes: ['Mail.Read', 'Unknown'] },
    { scopes: undefined }, { scopes: [] }, { scopes: ['Files.Read', 'Mail.Send'] },
  ]) {
    f.policy.tenants[tid] = { ...tenant, ...change };
    assert.throws(f.restart);
  }
  f.policy.tenants[tid] = tenant;
  const [read, files, send] = f.levels;
  for (const levels of [[], [read, files, { ...send, clientId: files.clientId }], [read, { ...files, id: 'read' }, send],
    [read, files, { ...send, clientId: undefined }], [read, files, { ...send, scopes: [...send.scopes, 'mail.read'] }]]) {
    f.options.levels = levels;
    assert.throws(f.restart);
  }
  f.options.levels = f.levels;
  f.restart();
  assert.equal((await f.call(pair.access_token)).status, 200);
});

test('SF5 failed token issuance commits neither a partial family nor a consumed code', async t => {
  const f = fixture(t);
  const code = await f.code();
  f.db.sql.exec(`CREATE TRIGGER fail_issue BEFORE INSERT ON broker_tokens
    WHEN new.kind='refresh' BEGIN SELECT RAISE(ABORT, 'failed'); END`);
  assert.equal((await f.exchange(code)).status, 503);
  f.restart();
  assert.equal(f.db.sql.exec('SELECT * FROM broker_tokens').length, 0);
  assert.deepEqual(f.db.sql.exec('SELECT kind FROM broker_records').map(row => row.kind), ['code']);
  f.db.sql.exec('DROP TRIGGER fail_issue');
  assert.equal((await f.exchange(code)).status, 200);
});

test('SF5 a wider non-Graph response is rejected at sign-in and retires a renewing grant', async t => {
  const f = fixture(t);
  f.upstream.fields.scope = 'Mail.Read Mail.Send';
  const start = await f.select('read');
  assert.equal((await f.broker.fetch(f.callback(start))).status, 503);
  assert.equal(f.db.sql.exec('SELECT * FROM broker_records').length, 0);
  f.upstream.fields = { expires_in: 120, scope: 'Mail.Read' };
  const read = await f.connect();
  f.upstream.fields.scope = 'Mail.Read User.Read';
  assert.equal((await f.refresh(read.refresh_token)).status, 400);
  f.restart();
  assert.equal((await f.call(read.access_token)).status, 401);
});

test('SF5 form schema upgrade keeps live scope grants and clears pending sign-ins and orphaned credentials', async t => {
  const f = fixture(t);
  const live = await f.connect();
  const abandoned = await f.connect('files');
  const { lineage } = await (await f.call(abandoned.access_token)).json();
  const page = await f.choices();
  const code = await f.code();
  f.db.sql.exec('UPDATE broker_policy SET version=?', 'levels-v1:' + opaque());
  f.db.sql.exec("UPDATE broker_records SET kind='obsolete' WHERE id=?", lineage);
  f.restart();
  assert.equal((await f.consent(page, 'send')).status, 400);
  assert.equal((await f.exchange(code)).status, 400);
  assert.equal((await f.refresh(abandoned.refresh_token)).status, 400);
  assert.equal(f.db.sql.exec('SELECT 1 FROM broker_tokens WHERE lineage=?', lineage).length, 0);
  assert.deepEqual((await (await f.call(live.access_token)).json()).scopes, ['Mail.Read']);
  assert.equal((await f.refresh(live.refresh_token)).status, 200);
});

test('Connections stored under the earlier marker keep their tokens and choices, and the new marker is not the earlier one', async t => {
  const f = fixture(t);
  const pairs = [await f.connect(), await f.connect('send')];
  const [chosen, whole] = await Promise.all(pairs.map(async pair => (await f.call(pair.access_token)).json()));
  // The oldest of these records have no choices.
  delete whole.selected;
  const policy = 'levels-v1:' + opaque();
  const vault = new Vault(f.db, f.env, f.options.audience);
  for (const { lineage, selected } of [chosen, whole]) {
    const family = { ...vault.read('family', lineage), policy, selected };
    vault.put('family', lineage, family, family);
  }
  f.db.sql.exec('UPDATE broker_policy SET version=?', policy);
  f.restart();
  for (const [i, state] of [chosen, whole].entries()) {
    assert.deepEqual(await (await f.call(pairs[i].access_token)).json(), state);
    const renewed = await (await f.refresh(pairs[i].refresh_token)).json();
    assert.deepEqual((await (await f.call(renewed.access_token)).json()).selected, state.selected);
  }
  // Builds before this one keep records only when the stored version starts with this marker.
  assert.ok(!f.db.sql.exec('SELECT version FROM broker_policy').one().version.startsWith('levels-v1:'));
});

test('Each level signs in, redeems and renews with its own application, at the same time and in isolation', async t => {
  const f = fixture(t);
  f.upstream.fields.expires_in = 700;
  const levels = ['read', 'send'];
  const pages = await Promise.all(levels.map(level => f.select(level)));
  const callbacks = await Promise.all(pages.map(page => f.broker.fetch(f.callback(page))));
  const pairs = await Promise.all(callbacks.map(async done => (await f.exchange(new URL(location(done)).searchParams.get('code'))).json()));
  const renewed = await Promise.all(pairs.map(async pair => (await f.refresh(pair.refresh_token)).json()));
  const states = await Promise.all(renewed.map(async pair => (await f.call(pair.access_token)).json()));
  assert.deepEqual(states.map(state => state.level), levels);
  assert.deepEqual(states.map(state => state.scopes), [['Mail.Read'], ['Mail.Read', 'Files.Read', 'Mail.Send']]);
  assert.equal(states[0].profile, states[1].profile);
  const used = type => f.upstream.calls.filter(call => call.get('grant_type') === type).map(call => call.get('client_id'));
  assert.deepEqual(used('authorization_code').toSorted(), [apps.read, apps.read, apps.read, apps.send]);
  assert.deepEqual(used('refresh_token').toSorted(), [apps.read, apps.send]);
  await f.revoke(renewed[1].refresh_token);
  assert.equal((await f.call(renewed[1].access_token)).status, 401);
  assert.equal((await f.call(renewed[0].access_token)).status, 200);
});

for (const audience of [undefined, 'https://graph.microsoft.com']) {
  test('Only the exact permissions of the level are accepted for ' + (audience ?? 'another API'), async t => {
    const f = fixture(t);
    if (audience) f.options.audience = audience;
    f.restart();
    for (const scope of [undefined, '', 'Mail.Read', 'Mail.Read Mail.Send', 'Mail.Read Files.Read Mail.Send', 'Mail.Read Files.Read Unknown.Read',
      'Mail.Read Mail.Read', 'Mail.Read api://other/Files.Read', 'Mail.Read  Files.Read']) {
      f.upstream.fields = { scope };
      const page = await f.select('files');
      assert.equal((await f.broker.fetch(f.callback(page))).status, 503);
      assert.equal(f.db.sql.exec('SELECT * FROM broker_records').length, 0);
      f.upstream.fields = { scope: 'openid Files.Read ' + f.options.audience + '/Mail.Read', expires_in: 120 };
      const pair = await f.connect('files');
      f.upstream.fields.scope = scope;
      const calls = f.upstream.calls.length;
      assert.equal((await f.refresh(pair.refresh_token)).status, 400);
      assert.equal(f.upstream.calls.length, calls + 1);
      assert.equal((await f.call(pair.access_token)).status, 401);
    }
  });
}

test('A code or token from another level’s application, and a changed application, are refused', async t => {
  const f = fixture(t);
  f.upstream.overrides = { aud: apps.read };
  assert.equal((await f.broker.fetch(f.callback(await f.select('send')))).status, 503);
  f.upstream.overrides = {};
  const read = await f.connect();
  const send = await f.connect('send');
  const previous = f.levels[2].clientId;
  f.levels[2].clientId = '77777777-7777-7777-7777-777777777777';
  f.restart();
  f.levels[2].clientId = previous;
  f.restart();
  assert.equal((await f.call(send.access_token)).status, 401);
  assert.equal((await f.call(read.access_token)).status, 200);
  f.levels[0].scopes.push('Files.Read');
  f.restart();
  assert.equal((await f.call(read.access_token)).status, 401);
});

test('Connections from the earlier permission picker end once and keep registrations and profiles', async t => {
  const f = fixture(t);
  const registered = await (await f.broker.fetch(new Request(issuer + '/register', { method: 'POST',
    headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ redirect_uris: ['https://a.example/cb'] }) }))).json();
  const old = await f.connect('send');
  const { profile } = await (await f.call(old.access_token)).json();
  f.db.sql.exec('UPDATE broker_policy SET version=?', 'client-v1:' + opaque());
  f.restart();
  assert.equal((await f.call(old.access_token)).status, 401);
  assert.equal((await f.refresh(old.refresh_token)).status, 400);
  assert.equal((await f.start({ client_id: registered.client_id, redirect_uri: 'https://a.example/cb' })).status, 303);
  const fresh = await f.connect();
  f.restart();
  const state = await (await f.call(fresh.access_token)).json();
  assert.equal(state.profile, profile);
  assert.equal(state.level, 'read');
});

const insertToken = (f, row) => f.db.sql.exec('INSERT INTO broker_tokens VALUES (?,?,?,?,?)', row.id, row.kind, row.lineage, row.generation, row.expires);
const tokenRow = (f, kind, lineage) => f.db.sql.exec('SELECT * FROM broker_tokens WHERE kind=? AND lineage=?', kind, lineage).one();
const lineageOf = async (f, pair) => (await (await f.call(pair.access_token)).json()).lineage;
const oldMarker = () => 'levels-v2:' + opaque();
// Leaves every connection as the previous build seals it. That build keeps a token list it does not know, and does not update it.
function sealAsPreviousBuild(f, tokens = family => family.tokens) {
  const vault = new Vault(f.db, f.env, f.options.audience);
  const policy = oldMarker();
  for (const { id } of f.db.sql.exec("SELECT id FROM broker_records WHERE kind='family'")) {
    const family = vault.read('family', id);
    vault.put('family', id, family, { ...family, tokens: tokens(family), policy });
  }
  f.db.sql.exec('UPDATE broker_policy SET version=?', policy);
}

test('A planted token row is refused, also after a restart and a policy change', async t => {
  const f = fixture(t);
  const pair = await f.connect();
  const lineage = await lineageOf(f, pair);
  const access = opaque();
  const refresh = opaque();
  const row = { lineage, generation: 1, expires: Date.now() + day };
  insertToken(f, { ...row, id: digest(access), kind: 'access' });
  insertToken(f, { ...tokenRow(f, 'refresh', lineage), id: digest(JSON.stringify([client, refresh])) });
  const refused = async () => {
    assert.equal((await f.call(access)).status, 401);
    assert.equal((await f.refresh(refresh)).status, 400);
  };
  await refused();
  f.restart();
  await refused();
  f.policy.version = 'v2';
  f.restart();
  await refused();
  // An edited marker makes the proxy clean up, and never makes it trust the rows again.
  f.db.sql.exec('UPDATE broker_policy SET version=?', oldMarker());
  f.restart();
  await refused();
  assert.equal((await f.call(pair.access_token)).status, 200);
  assert.equal((await f.refresh(pair.refresh_token)).status, 200);
});

test('A token row is refused after any change to its expiry, connection, generation or kind', async t => {
  const f = fixture(t);
  const pair = await f.connect();
  const lineage = await lineageOf(f, pair);
  const victim = await lineageOf(f, await f.connect('send'));
  for (const [kind, use, ok, refused] of [['access', () => f.call(pair.access_token), 200, 401], ['refresh', () => f.refresh(pair.refresh_token), 200, 400]]) {
    const row = tokenRow(f, kind, lineage);
    for (const change of [{ expires: row.expires + 1 }, { expires: row.expires + 80 * day }, { expires: row.expires - 1 }, { lineage: victim }, { generation: 2 },
      { kind: kind === 'access' ? 'refresh' : 'access' }]) {
      f.db.sql.exec('DELETE FROM broker_tokens WHERE id=?', row.id);
      insertToken(f, { ...row, ...change });
      assert.equal((await use()).status, refused, kind + JSON.stringify(change));
    }
    f.db.sql.exec('DELETE FROM broker_tokens WHERE id=?', row.id);
    insertToken(f, row);
    assert.equal((await use()).status, ok);
  }
});

test('A refresh token stays spent when its marker is deleted or turned back, and an intact marker still ends the connection', async t => {
  const f = fixture(t);
  const first = await f.connect();
  const lineage = await lineageOf(f, first);
  const unused = tokenRow(f, 'refresh', lineage);
  const second = await (await f.refresh(first.refresh_token)).json();
  const spent = tokenRow(f, 'spent', lineage);
  f.db.sql.exec('DELETE FROM broker_tokens WHERE id=?', spent.id);
  assert.equal((await f.refresh(first.refresh_token)).status, 400);
  for (const row of [unused, { ...spent, kind: 'refresh' }]) {
    insertToken(f, row);
    assert.equal((await f.refresh(first.refresh_token)).status, 400);
    f.restart();
    assert.equal((await f.refresh(first.refresh_token)).status, 400);
    f.db.sql.exec('DELETE FROM broker_tokens WHERE id=?', spent.id);
  }
  // The earlier access token keeps working until its own expiry.
  assert.equal((await f.call(first.access_token)).status, 200);
  assert.equal((await f.call(second.access_token)).status, 200);
  insertToken(f, spent);
  assert.equal((await f.refresh(first.refresh_token)).status, 400);
  assert.equal((await f.call(second.access_token)).status, 401);
  assert.equal((await f.refresh(second.refresh_token)).status, 400);
});

test('Connections from a build that did not seal its tokens keep them, and rows planted after the upgrade are refused', async t => {
  const f = fixture(t);
  const pairs = [await f.connect(), await f.connect('send')];
  const lineage = await lineageOf(f, pairs[0]);
  const legacy = tokenRow(f, 'access', lineage);
  sealAsPreviousBuild(f, () => undefined);
  f.restart();
  for (const pair of pairs) assert.equal((await f.call(pair.access_token)).status, 200);
  const planted = opaque();
  insertToken(f, { ...legacy, id: digest(planted) });
  // The marker of the installation is not authenticated. Turning it back must not repeat the upgrade.
  f.db.sql.exec('UPDATE broker_policy SET version=?', oldMarker());
  f.restart();
  assert.equal((await f.call(planted)).status, 401);
  for (const pair of pairs) {
    const next = await f.refresh(pair.refresh_token);
    assert.equal(next.status, 200);
    assert.equal((await f.call((await next.json()).access_token)).status, 200);
  }
});

test('Tokens issued by the previous build during a rollback work after the next upgrade', async t => {
  const f = fixture(t);
  const pair = await f.connect();
  const lineage = await lineageOf(f, pair);
  const before = tokenRow(f, 'refresh', lineage);
  const refresh = opaque();
  sealAsPreviousBuild(f);
  // What the previous build stores when it renews.
  f.db.sql.exec("UPDATE broker_tokens SET kind='spent' WHERE id=?", before.id);
  insertToken(f, { ...before, id: digest(JSON.stringify([client, refresh])) });
  f.restart();
  assert.equal((await f.refresh(refresh)).status, 200);
  assert.equal((await f.refresh(pair.refresh_token)).status, 400);
  assert.equal((await f.call(pair.access_token)).status, 401);
});

test('A sealed record holds a bounded number of earlier access tokens', async t => {
  const f = fixture(t);
  const first = await f.connect();
  let current = first;
  for (let i = 0; i < 64; i++) current = await (await f.refresh(current.refresh_token)).json();
  assert.equal((await f.call(first.access_token)).status, 200);
  current = await (await f.refresh(current.refresh_token)).json();
  assert.equal((await f.call(first.access_token)).status, 401);
  assert.equal((await f.call(current.access_token)).status, 200);
});

test('A key can be removed after rotation, and removing it earlier stops the start until it is back', async t => {
  const f = fixture(t);
  const pair = await f.connect();
  const spent = pair.refresh_token;
  const current = await (await f.refresh(spent)).json();
  const { a } = JSON.parse(f.env.BROKER_KEYS).keys;
  const b = opaque();
  const keys = value => { f.env.BROKER_KEYS = JSON.stringify(value); };
  const stored = () => JSON.stringify(['broker_records', 'broker_tokens', 'broker_policy'].map(table => f.db.sql.exec('SELECT * FROM ' + table).toArray()));
  const before = stored();
  keys({ active: 'b', keys: { b } });
  assert.throws(f.restart, /Missing encryption key/);
  assert.equal(stored(), before);
  keys({ active: 'a', keys: { a } });
  f.restart();
  assert.equal((await f.call(current.access_token)).status, 200);
  keys({ active: 'b', keys: { a, b } });
  f.restart();
  assert.deepEqual(f.db.sql.exec('SELECT DISTINCT kid FROM broker_records').map(row => row.kid), ['b']);
  assert.equal((await f.call(current.access_token)).status, 200);
  keys({ active: 'b', keys: { b } });
  f.restart();
  assert.equal((await f.call(current.access_token)).status, 200);
  const next = await (await f.refresh(current.refresh_token)).json();
  assert.equal((await f.call(next.access_token)).status, 200);
  assert.equal((await f.refresh(spent)).status, 400);
  assert.equal((await f.call(next.access_token)).status, 401);
});

test('An unfinished sign-in under a removed key stops the start for at most ten minutes', async t => {
  const advance = clock(t);
  const f = fixture(t);
  await f.start();
  const b = opaque();
  f.env.BROKER_KEYS = JSON.stringify({ active: 'b', keys: { b } });
  assert.throws(f.restart, /Missing encryption key/);
  advance(600_000);
  f.restart();
  await f.connect();
});

test('A damaged connection record stops the start until it is repaired, removed or expired', async t => {
  const advance = clock(t);
  const f = fixture(t);
  const pair = await f.connect();
  const lineage = await lineageOf(f, await f.connect('send'));
  const { body } = f.db.sql.exec('SELECT body FROM broker_records WHERE id=?', lineage).one();
  const set = value => f.db.sql.exec('UPDATE broker_records SET body=? WHERE id=?', value, lineage);
  const [kid, bytes] = JSON.parse(body);
  const damaged = JSON.stringify([kid, (bytes[0] === 'A' ? 'B' : 'A') + bytes.slice(1)]);
  set(damaged);
  assert.throws(f.restart);
  set(body);
  f.restart();
  assert.equal((await f.call(pair.access_token)).status, 200);
  set(damaged);
  f.db.sql.exec('UPDATE broker_records SET expires=expires+1 WHERE id=?', lineage);
  assert.throws(f.restart);
  f.db.sql.exec('DELETE FROM broker_records WHERE id=?', lineage);
  f.restart();
  assert.equal((await f.call(pair.access_token)).status, 200);
  const only = f.db.sql.exec("SELECT id FROM broker_records WHERE kind='family'").one().id;
  f.db.sql.exec('UPDATE broker_records SET body=? WHERE id=?', damaged, only);
  assert.throws(f.restart);
  advance(30 * day);
  f.restart();
  await f.connect();
});

test('A sealed record is refused after its owner or expiry is edited', async t => {
  const f = fixture(t);
  const pair = await f.connect();
  for (const edit of ["subject='x'", 'expires=expires+1', 'generation=2']) {
    const row = f.db.sql.exec("SELECT * FROM broker_records WHERE kind='family'").one();
    f.db.sql.exec('UPDATE broker_records SET ' + edit);
    assert.equal((await f.call(pair.access_token)).status, 503, edit);
    f.db.sql.exec('UPDATE broker_records SET subject=?, expires=?, generation=?', row.subject, row.expires, row.generation);
  }
  assert.equal((await f.call(pair.access_token)).status, 200);
});

test('An earlier copy of a sealed connection brings back only the tokens it lists', async t => {
  const f = fixture(t);
  const first = await f.connect();
  const lineage = await lineageOf(f, first);
  const saved = f.db.sql.exec('SELECT * FROM broker_records WHERE id=?', lineage).one();
  const row = tokenRow(f, 'access', lineage);
  const second = await (await f.refresh(first.refresh_token)).json();
  f.db.sql.exec('UPDATE broker_records SET expires=?, body=? WHERE id=?', saved.expires, saved.body, lineage);
  const planted = opaque();
  insertToken(f, { ...row, id: digest(planted) });
  f.restart();
  assert.equal((await f.call(first.access_token)).status, 200);
  assert.equal((await f.call(second.access_token)).status, 401);
  assert.equal((await f.call(planted)).status, 401);
});

test('An upgrade keeps only the newest access tokens and the refresh token, and a renewal after it drops no more', async t => {
  const f = fixture(t);
  const pairs = [await f.connect()];
  for (let i = 0; i < 66; i++) pairs.push(await (await f.refresh(pairs.at(-1).refresh_token)).json());
  sealAsPreviousBuild(f, () => undefined);
  // SQLite promises no order unless a query asks for one.
  f.db.sql.exec('PRAGMA reverse_unordered_selects=ON');
  f.restart();
  const kept = async () => {
    for (const [i, status] of [[0, 401], [2, 401], [3, 200], [66, 200]]) assert.equal((await f.call(pairs[i].access_token)).status, status, String(i));
  };
  await kept();
  assert.equal((await f.refresh(pairs.at(-1).refresh_token)).status, 200);
  await kept();
});

test('A record sealed by the previous build that appears after the start is refused', async t => {
  const f = fixture(t);
  const pair = await f.connect();
  sealAsPreviousBuild(f, () => undefined);
  assert.equal((await f.call(pair.access_token)).status, 401);
  assert.equal((await f.refresh(pair.refresh_token)).status, 400);
});

test('A grant in use ends when its access token leaves the sealed list', async t => {
  const f = fixture(t);
  let current = await f.connect();
  const { handle } = f.options;
  let held;
  f.options.handle = (request, grant) => { held = grant; return handle(request, grant); };
  await f.call(current.access_token);
  for (let i = 0; i < 64; i++) current = await (await f.refresh(current.refresh_token)).json();
  held.recheck();
  await f.refresh(current.refresh_token);
  assert.throws(() => held.recheck());
});

test('A renewal is withheld when its refresh token row no longer matches the sealed list', async t => {
  const f = fixture(t);
  const pair = await f.connect();
  const previous = f.db.getAlarm;
  f.db.getAlarm = async () => {
    f.db.getAlarm = previous;
    f.db.sql.exec("UPDATE broker_tokens SET expires=expires+1 WHERE kind='refresh'");
    return previous();
  };
  const result = await f.refresh(pair.refresh_token);
  assert.equal(result.status, 400);
  assert.doesNotMatch(await result.text(), /access_token|refresh_token/);
});
