import assert from 'node:assert/strict';
import { test } from 'node:test';
import { cookie, csrf, fixture, issuer, location, other, post } from './flow.mjs';

function effects(t) {
  const f = fixture(t);
  const invalidations = [];
  f.options.invalidate = (lineage, retire) => { invalidations.push({ lineage, retire }); };
  f.restart();
  return { f, invalidations };
}

test('M4 preserve lineage guards across reductions and replacements, including disjoint choices', async t => {
  const { f, invalidations } = effects(t);
  const first = await f.connect(['read', 'file']);
  const { lineage } = await (await f.call(first.access_token)).json();
  const partial = await f.connect(['read'], first.access_token);
  const interim = await f.consent(await f.review(['send'], partial.access_token));
  assert.equal((await f.call(partial.access_token)).status, 401);
  assert.equal((await f.refresh(partial.refresh_token)).status, 400);
  assert.equal(f.db.sql.exec("SELECT * FROM broker_records WHERE kind='family'").length, 0);
  f.restart();
  const result = await f.broker.fetch(f.callback(interim));
  const exchanged = await f.exchange(new URL(location(result)).searchParams.get('code'));
  assert.equal(exchanged.status, 200);
  const successor = await exchanged.json();
  const grant = await (await f.call(successor.access_token)).json();
  assert.equal(grant.lineage, lineage);
  assert.equal(grant.generation, 3);
  assert.deepEqual(grant.rights, ['send']);
  assert.deepEqual(invalidations, Array(4).fill({ lineage, retire: false }));
  await f.revoke(partial.refresh_token);
  assert.equal((await f.call(successor.access_token)).status, 200);
  await f.revoke(successor.access_token);
  assert.deepEqual(invalidations.at(-1), { lineage, retire: true });
});

test('M4 revocation, timeout or cancellation of a disjoint replacement cannot restore withdrawn authority', async t => {
  const { f, invalidations } = effects(t);
  let now = Date.now();
  t.mock.method(Date, 'now', () => now);
  for (const stop of ['revoke', 'expired-code', 'timeout', 'cancel', 'withdraw']) {
    const first = await f.connect(['read']);
    const interim = await f.consent(await f.review(['send'], first.access_token));
    const callback = f.callback(interim);
    if (stop === 'revoke' || stop === 'expired-code') {
      const success = await f.broker.fetch(callback);
      const code = new URL(location(success)).searchParams.get('code');
      if (stop === 'expired-code') {
        now += 60_000;
        await f.broker.alarm();
      } else await f.revoke(first.refresh_token);
      assert.equal((await f.exchange(code)).status, 400);
    } else if (stop === 'timeout') {
      now += 600_000;
      await f.broker.alarm();
    } else if (stop === 'cancel') {
      const url = new URL(callback.url);
      url.searchParams.delete('code');
      url.searchParams.set('error', 'access_denied');
      const response = await f.broker.fetch(new Request(url, { headers: callback.headers }));
      assert.equal(new URL(location(response)).searchParams.get('error'), 'access_denied');
    } else {
      f.tenant.invited = [];
      f.restart();
    }
    assert.equal((await f.broker.fetch(callback)).status, 400);
    assert.equal((await f.call(first.access_token)).status, 401);
    assert.equal((await f.refresh(first.refresh_token)).status, 400);
    assert.deepEqual(invalidations.splice(0).map(item => item.retire), [false, true]);
    assert.equal(f.db.sql.exec('SELECT * FROM broker_records').length, 0);
  }
});

test('M3 cancellation records only the one authenticated, current confirmation. Acknowledgment is confirmation-only', async t => {
  const f = fixture(t);
  const pair = await f.connect(['read', 'send']);
  const { rev } = await (await f.call(pair.access_token)).json();
  const canceled = [];
  const confirmed = [];
  f.options.handle = async (_request, grant) => new Response(grant.approvalLink('specific'));
  f.options.approval = {
    async preview() { return '<p>Preview</p>'; },
    async confirm(ref, grant, acknowledgment) {
      confirmed.push({ ref, rev: grant.rev, acknowledgment });
      return new Response(null);
    },
    cancel(ref, grant) { canceled.push({ ref, rev: grant.rev }); },
  };
  async function begin() {
    const link = await (await f.call(pair.access_token)).text();
    return f.broker.fetch(new Request(link));
  }
  async function preview(claims) {
    return f.broker.fetch(f.callback(await f.consent(await begin()), claims));
  }
  async function submit(page, acknowledgments) {
    return f.broker.fetch(post(issuer + '/oauth/consent', [
      ['csrf', await csrf(page)], ['decision', 'allow'], ...acknowledgments.map(value => ['acknowledgment', value]),
    ], { Cookie: cookie(page), Origin: issuer }));
  }
  assert.equal((await f.consent(await begin(), [], 'cancel')).status, 200);
  assert.equal((await preview({ oid: other })).status, 400);
  assert.equal((await submit(await begin(), ['foreign'])).status, 400);
  const review = await preview();
  assert.equal((await f.consent(review, [], 'cancel', { Cookie: '' })).status, 400);
  assert.deepEqual(canceled, []);
  assert.equal((await f.consent(review, [], 'cancel')).status, 200);
  assert.equal((await f.consent(review, [], 'cancel')).status, 400);
  assert.equal((await f.consent(review)).status, 400);
  assert.equal((await submit(await preview(), ['duplicate', 'duplicate'])).status, 400);
  assert.equal((await submit(await preview(), ['a'.repeat(513)])).status, 400);
  assert.deepEqual(confirmed, []);
  assert.equal((await submit(await preview(), ['opaque'])).status, 200);
  assert.deepEqual(confirmed, [{ ref: 'specific', rev, acknowledgment: 'opaque' }]);
  const stale = await preview();
  await f.consent(await f.review(['read'], pair.access_token));
  assert.equal((await f.consent(stale, [], 'cancel')).status, 400);
  assert.deepEqual(canceled, [{ ref: 'specific', rev }]);
});

test('SF8 a disjoint replacement retires authority before callback, even when adding tokens fails', async t => {
  const { f } = effects(t);
  for (const failure of ['provider', 'mint']) {
    const prior = await f.connect(['read']);
    const { lineage, generation } = await (await f.call(prior.access_token)).json();
    const interim = await f.consent(await f.review(['send'], prior.access_token));
    async function assertRevokeOnly() {
      const row = f.db.sql.exec('SELECT kind, generation FROM broker_records WHERE id=?', lineage).one();
      assert.equal(row.kind, 'replacement');
      assert.equal(row.generation, generation);
      assert.equal(f.db.sql.exec("SELECT * FROM broker_records WHERE kind='family' AND lineage=?", lineage).length, 0);
      const calls = f.upstream.calls.length;
      assert.equal((await f.call(prior.access_token)).status, 401);
      assert.equal((await f.refresh(prior.refresh_token)).status, 400);
      assert.equal(f.upstream.calls.length, calls);
    }
    await assertRevokeOnly();
    f.restart();
    await assertRevokeOnly();
    let code;
    if (failure === 'provider') {
      f.upstream.status = 503;
      assert.equal((await f.broker.fetch(f.callback(interim))).status, 503);
      f.upstream.status = 200;
    } else {
      const result = await f.broker.fetch(f.callback(interim));
      code = new URL(location(result)).searchParams.get('code');
      f.db.db.exec(`CREATE TRIGGER fail_mint BEFORE INSERT ON broker_tokens
        WHEN new.kind='refresh' BEGIN SELECT RAISE(ABORT, 'synthetic mint failure'); END`);
      assert.equal((await f.exchange(code)).status, 503);
      f.db.db.exec('DROP TRIGGER fail_mint');
    }
    await assertRevokeOnly();
    f.restart();
    await assertRevokeOnly();
    assert.equal((await f.revoke(failure === 'provider' ? prior.access_token : prior.refresh_token)).status, 200);
    assert.equal(f.db.sql.exec('SELECT * FROM broker_records WHERE lineage=?', lineage).length, 0);
    f.restart();
    if (code) assert.equal((await f.exchange(code)).status, 400);
    assert.equal((await f.call(prior.access_token)).status, 401);
  }
});
