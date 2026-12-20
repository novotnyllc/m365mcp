import assert from 'node:assert/strict';
import { test } from 'node:test';
import { opaque } from '../src/clients.ts';
import { Keyring } from '../src/state.ts';
import { fixture, location, oid, other, tid } from './flow.mjs';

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
  const response = await f.consent(await f.start());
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
  assert.equal((await f.consent(browser)).status, 400);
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
    assert.equal((await f.revoke(grant[field], 'other')).status, 400);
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
  const second = await f.connect(['file']);
  const a = await (await f.call(first.access_token)).json();
  const b = await (await f.call(second.access_token)).json();
  assert.equal(a.profile, b.profile);
  assert.notEqual(a.lineage, b.lineage);
  assert.notEqual(a.rev, b.rev);
  const rows = f.db.sql.exec("SELECT * FROM broker_records WHERE kind='family'").toArray();
  assert.equal(rows.length, 2);
  const stored = JSON.stringify([rows, f.db.sql.exec('SELECT * FROM broker_tokens').toArray()]);
  for (const forbidden of [first.access_token, first.refresh_token, 'synthetic-upstream', '<signed>', 'ReadWrite', tid]) {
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

test('SF5 rights, effects, limits and reviewed scopes stay frozen even across rollback and release expansion', async t => {
  const f = fixture(t);
  const grant = await f.connect(['read', 'file']);
  const before = await (await f.call(grant.access_token)).json();
  assert.deepEqual(before.eligible, { read: 'on', file: 'on', send: 'off', pending: 'admin-pending' });
  f.rights[0].label = 'Localized label';
  f.restart();
  assert.deepEqual(await (await f.call(grant.access_token)).json(), before);
  f.rights[1].limits.target = 'wider';
  f.restart();
  f.rights[1].limits.target = 'sample';
  f.tenant.approved.push('Calendar');
  f.tenant.rights.push('forbidden');
  f.restart();
  const after = await (await f.call(grant.access_token)).json();
  assert.deepEqual(after.rights, ['read']);
  assert.equal(after.eligible.file, 'off');
  assert.equal(after.eligible.pending, 'off');
  assert.equal(after.eligible.forbidden, 'off');
  assert.notEqual(after.rev, before.rev);
  const refreshed = await (await f.refresh(grant.refresh_token)).json();
  assert.deepEqual((await (await f.call(refreshed.access_token)).json()).rights, ['read']);
  f.tenant.approved = ['Send'];
  f.restart();
  f.tenant.approved.push('ReadWrite');
  f.restart();
  assert.equal((await f.call(grant.access_token)).status, 401);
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
  assert.equal((await f.consent(consent, ['read'])).status, 400);
  assert.equal((await f.call(first.access_token)).status, 401);
  assert.equal((await f.call(second.access_token)).status, 401);
  const fresh = await f.connect();
  assert.notEqual((await (await f.call(fresh.access_token)).json()).profile, before.profile);
});

test('SF8 cancel before save changes nothing. Confirmed restrictions survive failed additions and stale tabs', async t => {
  const f = fixture(t);
  const first = await f.connect(['read', 'file']);
  const sibling = await f.connect(['file']);
  const before = await (await f.call(first.access_token)).json();
  const consent = await f.review(['read'], first.access_token);
  await f.consent(consent, [], 'cancel');
  assert.deepEqual(await (await f.call(first.access_token)).json(), before);
  const stale = await f.review(['read', 'file', 'send'], first.access_token);
  const valid = await f.review(['read', 'send'], first.access_token);
  const delegated = await f.consent(valid);
  assert.equal((await f.consent(stale)).status, 400);
  f.upstream.fields.scope = 'ReadWrite';
  assert.ok((await f.broker.fetch(f.callback(delegated))).status >= 400);
  const after = await (await f.call(first.access_token)).json();
  assert.equal(after.revision, before.revision + 1);
  assert.deepEqual(after.rights, ['read']);
  assert.deepEqual((await (await f.call(sibling.access_token)).json()).rights, ['file']);
  const rotated = await (await f.refresh(first.refresh_token)).json();
  assert.deepEqual((await (await f.call(rotated.access_token)).json()).rights, ['read']);
});

test('SF8 only exact same-account replacement commits, only one redemption wins, old family retired', async t => {
  const f = fixture(t);
  const grant = await f.connect();
  const old = await (await f.call(grant.access_token)).json();
  assert.equal((await f.choices(grant.access_token, { oid: other })).status, 400);
  const codes = await Promise.all([f.code(['read', 'file'], grant.access_token), f.code(['read', 'send'], grant.access_token)]);
  const responses = await Promise.all(codes.map(code => f.exchange(code)));
  assert.deepEqual(responses.map(r => r.status).sort(), [200, 400]);
  const fresh = await responses.find(r => r.ok).json();
  const after = await (await f.call(fresh.access_token)).json();
  assert.equal(after.lineage, old.lineage);
  assert.equal(after.profile, old.profile);
  assert.equal(after.generation, old.generation + 1);
  assert.equal(after.revision, old.revision + 1);
  assert.equal(after.rights.length, 2);
  assert.equal((await f.call(grant.access_token)).status, 401);
  assert.equal((await f.refresh(grant.refresh_token)).status, 400);
});

test('SF8 all off during renewal revokes family and late credentials cannot restore it', async t => {
  const f = fixture(t);
  f.upstream.fields.expires_in = 120;
  const first = await f.connect();
  const review = await f.review([], first.access_token);
  const started = Promise.withResolvers();
  const release = Promise.withResolvers();
  f.upstream.beforeToken = () => { started.resolve(); return release.promise; };
  const refresh = f.refresh(first.refresh_token);
  await started.promise;
  const result = await f.consent(review);
  assert.equal(new URL(location(result)).searchParams.get('error'), 'access_denied');
  release.resolve();
  assert.equal((await refresh).status, 400);
  assert.equal((await f.call(first.access_token)).status, 401);
  assert.equal(f.db.sql.exec("SELECT * FROM broker_records WHERE kind='family'").length, 0);
});

test('SF5 concurrent renewal is serialized and revoked reads never dispatch or release', async t => {
  const f = fixture(t);
  f.upstream.fields.expires_in = 20;
  const grant = await f.connect();
  let sent = 0;
  const started = Promise.withResolvers();
  const release = Promise.withResolvers();
  f.upstream.beforeToken = () => { started.resolve(); return release.promise; };
  f.options.handle = async (_request, context) => context.dispatch('read', () => async () => {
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

test('SF5 claim is transactional, local rights checked before prepare, stale output discarded', async t => {
  const f = fixture(t);
  const grant = await f.connect();
  const started = Promise.withResolvers();
  const release = Promise.withResolvers();
  let prepared = 0;
  let sent = 0;
  f.db.sql.exec('CREATE TABLE claims(state TEXT)');
  const prepare = bearer => {
    prepared++;
    assert.match(bearer, /^upstream-/);
    return async () => {
      assert.equal(f.db.sql.exec('SELECT state FROM claims').one().state, 'dispatching');
      sent++;
      started.resolve();
      await release.promise;
      return new Response('sensitive');
    };
  };
  f.options.handle = async (_request, context) => context.dispatch('file', prepare);
  assert.ok((await f.call(grant.access_token)).status >= 400);
  assert.equal(prepared, 0);
  f.options.handle = async (_request, context) => context.dispatch('read', prepare, () => {
    f.db.sql.exec("INSERT INTO claims VALUES ('dispatching')");
    throw Error('boom');
  });
  assert.equal((await f.call(grant.access_token)).status, 503);
  assert.equal(f.db.sql.exec('SELECT * FROM claims').length, 0);
  assert.equal(sent, 0);
  f.options.handle = async (_request, context) => context.dispatch('read', prepare, () => {
    f.db.sql.exec("INSERT INTO claims VALUES ('dispatching')");
  });
  const pending = f.call(grant.access_token);
  await started.promise;
  await f.revoke(grant.access_token);
  release.resolve();
  const result = await pending;
  assert.equal(result.status, 401);
  assert.doesNotMatch(await result.text(), /sensitive/);
  assert.equal(sent, 1);
});

test('M3 approval requires independent matching identity and one-use proof bound to one grant', async t => {
  const f = fixture(t);
  const grant = await f.connect();
  let previews = 0;
  let changes = 0;
  const original = (await (await f.call(grant.access_token)).json()).lineage;
  f.options.handle = async (_request, context) => new Response(context.approvalLink('exact-change'));
  f.options.approval = {
    async preview(ref, ctx) {
      assert.equal(ref, 'exact-change');
      assert.equal(ctx.lineage, original);
      previews++;
      return '<p>Private preview</p>';
    },
    async confirm(ref, ctx) {
      assert.equal(ref, 'exact-change');
      assert.equal(ctx.lineage, original);
      changes++;
      return new Response('Approved');
    },
  };
  async function signIn() {
    const link = await (await f.call(grant.access_token)).text();
    const page = await f.broker.fetch(new Request(link));
    assert.doesNotMatch(await page.clone().text(), /Private preview|signed/);
    assert.ok((await f.broker.fetch(new Request(link))).ok);
    const login = await f.consent(page);
    assert.equal((await f.broker.fetch(new Request(link))).status, 400);
    return login;
  }
  const wrong = await f.broker.fetch(f.callback(await signIn(), { oid: other }));
  assert.equal(wrong.status, 400);
  assert.equal(previews, 0);
  const preview = await f.broker.fetch(f.callback(await signIn()));
  assert.match(await preview.clone().text(), /Private preview/);
  assert.equal(changes, 0);
  assert.equal((await f.consent(preview)).status, 200);
  assert.equal((await f.consent(preview)).status, 400);
  assert.equal(changes, 1);
  const stale = await f.broker.fetch(f.callback(await signIn()));
  await f.revoke(grant.access_token);
  assert.equal((await f.consent(stale)).status, 400);
  assert.equal(changes, 1);
});

test('SF5 transient outage does not retire a grant, verified membership or minimum scope loss does', async t => {
  const f = fixture(t);
  f.upstream.fields.expires_in = 700;
  const grant = await f.connect(['read', 'send']);
  f.upstream.status = 500;
  assert.equal((await f.refresh(grant.refresh_token)).status, 503);
  assert.equal((await f.call(grant.access_token)).status, 200);
  f.upstream.status = 200;
  f.upstream.fields.scope = 'ReadWrite';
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

test('SF5 a concurrent reduction joins the same upstream renewal and retains only the restricted ceiling', async t => {
  const f = fixture(t);
  f.upstream.fields.expires_in = 700;
  const grant = await f.connect(['read', 'send']);
  const review = await f.review(['read'], grant.access_token);
  const started = Promise.withResolvers();
  const release = Promise.withResolvers();
  f.upstream.beforeToken = () => { started.resolve(); return release.promise; };
  const stale = f.refresh(grant.refresh_token);
  await started.promise;
  assert.equal((await f.consent(review)).status, 303);
  const reduced = f.refresh(grant.refresh_token);
  await new Promise(resolve => setImmediate(resolve));
  release.resolve();
  assert.equal((await stale).status, 400);
  const result = await reduced;
  assert.equal(result.status, 200);
  assert.equal(f.upstream.calls.filter(c => c.get('grant_type') === 'refresh_token').length, 1);
  const { access_token } = await result.json();
  assert.deepEqual((await (await f.call(access_token)).json()).rights, ['read']);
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

test('M1 consent binds the delegated profile, ignores routing fields, limits labels and closes dispatch', async t => {
  const f = fixture(t);
  f.tenant.label = 'Approved tenant';
  let retained;
  let calls = 0;
  f.options.profile = async (identity, dispatch) => {
    assert.equal(identity.name, 'Second leg');
    assert.equal(identity.nickname, f.tenant.label);
    retained = dispatch;
    return dispatch(token => {
      assert.match(token, /^upstream-/);
      return async () => {
        calls++;
        return { ...identity, oid: other, name: 'Display', email: 'untrusted\n@example.org' };
      };
    });
  };
  f.options.handle = async (_request, grant) => Response.json(grant.identity);
  f.restart();
  const login = await f.consent(await f.review(['read']));
  const result = await f.broker.fetch(f.callback(login, { name: 'Second leg' }));
  const code = new URL(location(result)).searchParams.get('code');
  const grant = await (await f.exchange(code)).json();
  const account = await (await f.call(grant.access_token)).json();
  assert.notEqual(account.oid, other);
  assert.equal(account.name, 'Display');
  assert.equal(account.nickname, f.tenant.label);
  assert.equal(account.email, undefined);
  await assert.rejects(retained(() => async () => calls++));
  assert.equal(calls, 1);
});

test('M1 withdrawing the invitation during profile lookup discards the result and issues no code', async t => {
  const f = fixture(t);
  const started = Promise.withResolvers();
  const release = Promise.withResolvers();
  f.options.profile = (_identity, dispatch) => dispatch(() => async () => {
    started.resolve();
    await release.promise;
    return { name: 'private' };
  });
  const login = await f.consent(await f.review(['read']));
  const pending = f.broker.fetch(f.callback(login));
  await started.promise;
  f.tenant.invited = [];
  f.restart();
  release.resolve();
  const response = await pending;
  assert.equal(response.status, 400);
  assert.equal(location(response), null);
  assert.doesNotMatch(await response.text(), /private/);
  assert.equal(f.db.sql.exec("SELECT * FROM broker_records WHERE kind='code'").length, 0);
});

test('SF5 rotation releases the new pair under a narrower ceiling but never after replacement', async t => {
  const f = fixture(t);
  for (const replace of [false, true]) {
    const grant = await f.connect(['read', 'send']);
    const review = await f.review(['read'], grant.access_token);
    const handle = f.options.handle;
    let recheck;
    f.options.handle = async (_request, context) => {
      recheck = context.recheck;
      return new Response(null);
    };
    assert.equal((await f.call(grant.access_token)).status, 200);
    f.options.handle = handle;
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
    const delegated = await f.consent(review);
    assert.equal(delegated.status, 303);
    assert.throws(recheck);
    if (replace) {
      const callback = await f.broker.fetch(f.callback(delegated));
      assert.equal((await f.exchange(new URL(location(callback)).searchParams.get('code'))).status, 200);
    }
    release.resolve();
    const response = await pending;
    if (replace) {
      assert.equal(response.status, 400);
      assert.doesNotMatch(await response.text(), /access_token|refresh_token/);
    } else {
      assert.equal(response.status, 200);
      const pair = await response.json();
      const next = await f.refresh(pair.refresh_token);
      assert.equal(next.status, 200);
      for (const token of [grant.access_token, pair.access_token, (await next.json()).access_token]) {
        assert.deepEqual((await (await f.call(token)).json()).rights, ['read']);
      }
    }
  }
});

test('SF5 spent refresh and code proofs cannot retire a successor sharing the same lineage', async t => {
  const advance = clock(t);
  const f = fixture(t);
  const originalCode = await f.code(['read']);
  const original = await (await f.exchange(originalCode)).json();
  const rotated = await (await f.refresh(original.refresh_token)).json();
  const first = await (await f.call(rotated.access_token)).json();
  const cutoff = Date.now() + 90 * day;
  advance(1_000);
  const next = await f.connect(['read', 'file'], rotated.access_token);
  const second = await (await f.call(next.access_token)).json();
  assert.equal(first.lineage, second.lineage);
  assert.equal(second.generation, first.generation + 1);
  const previous = f.db.sql.exec('SELECT * FROM broker_tokens WHERE generation=? ORDER BY kind', first.generation);
  assert.deepEqual(previous.map(row => row.kind), ['redeemed', 'spent']);
  assert.ok(previous.every(row => row.lineage === second.lineage && row.expires === cutoff));
  const replay = async () => {
    assert.equal((await f.exchange(originalCode)).status, 400);
    assert.equal((await f.refresh(original.refresh_token)).status, 400);
    assert.equal((await f.refresh(rotated.refresh_token)).status, 400);
    for (const token of [original.refresh_token, rotated.access_token, rotated.refresh_token]) {
      assert.equal((await f.revoke(token)).status, 200);
    }
  };
  f.restart();
  await replay();
  assert.deepEqual(await (await f.call(next.access_token)).json(), second);
  const interim = await f.consent(await f.review(['send'], next.access_token));
  await replay();
  const approved = await f.broker.fetch(f.callback(interim));
  const successor = await (await f.exchange(new URL(location(approved)).searchParams.get('code'))).json();
  await replay();
  assert.deepEqual((await (await f.call(successor.access_token)).json()).rights, ['send']);
  const current = await (await f.refresh(successor.refresh_token)).json();
  assert.equal((await f.revoke(successor.refresh_token)).status, 200);
  assert.equal((await f.call(current.access_token)).status, 401);
  assert.equal((await f.refresh(current.refresh_token)).status, 400);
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
  const replacement = await f.connect(['file'], rotated.access_token);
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
  assert.equal((await f.refresh(replacement.refresh_token)).status, 400);
  assert.equal((await f.call(fresh.access_token)).status, 200);
});
