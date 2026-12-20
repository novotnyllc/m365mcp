import assert from 'node:assert/strict';
import test from 'node:test';
import { screen } from '../src/screen.ts';
import { digest } from '../src/clients.ts';
import { Vault } from '../src/state.ts';
import { Signals } from '../src/signals.ts';
import { auth, fixture, issuer, location, resource } from './flow.mjs';

const check = issuer + '/clients/connection-check.json';
const codex = auth.client_id;
const native = { client_id: check };

async function checkReview(f, selected, prior) {
  const login = await f.consent(await f.start(native, prior));
  const page = await f.broker.fetch(f.callback(login));
  return f.consent(page, selected);
}

async function checkCode(f, selected = ['read'], prior) {
  const login = await f.consent(await checkReview(f, selected, prior));
  const callback = await f.broker.fetch(f.callback(login));
  const url = new URL(location(callback));
  assert.equal(url.origin + url.pathname, auth.redirect_uri);
  assert.equal(url.searchParams.get('state'), auth.state);
  assert.equal(url.searchParams.get('iss'), issuer);
  return url.searchParams.get('code');
}

async function connect(f, selected, prior) {
  const response = await f.exchange(await checkCode(f, selected, prior), native);
  assert.equal(response.status, 200);
  return response.json();
}

test('SF1 the issuer serves one exact public native document, independent of host headers and request fields', async t => {
  const f = fixture(t);
  const get = (url, method = 'GET') => f.broker.fetch(new Request(url, { method, headers: {
    'X-Forwarded-Host': 'wrong.example', 'X-Forwarded-Proto': 'http',
  } }));
  const response = await get(check);
  assert.equal(response.status, 200);
  assert.equal(response.headers.has('Set-Cookie'), false);
  assert.deepEqual(await response.json(), {
    client_id: check, client_name: 'Connection check', application_type: 'native',
    redirect_uris: ['http://127.0.0.1/callback'], token_endpoint_auth_method: 'none',
    grant_types: ['authorization_code', 'refresh_token'], response_types: ['code'], scope: 'mcp',
  });
  for (const url of [check + '/', check + '?redirect_uri=other', check + '?', check + '#x',
    check.replace('resource.', 'other.'), check.replace('https:', 'http:')]) assert.ok(!(await get(url)).ok);
  assert.equal((await get(check, 'POST')).status, 400);
  for (const params of [
    { client_id: check + '?x' }, { client_id: check + '/' }, { client_id: check.replace('resource.', 'other.') },
    { client_id: check.replace('https:', 'http:') }, { client_name: 'Connection check' }, { scope: 'Mail.Read' },
    { resource: resource + '/' }, { code_challenge_method: 'plain' },
    ...['localhost:4300/callback', '127.0.0.1/callback', '127.0.0.1:65536/callback', '127.0.0.1:0/callback',
      '127.0.0.1:01/callback', '127.0.0.1:12/callback?', '127.0.0.1:12/other', '127.0.0.2:12/callback']
      .map(suffix => ({ redirect_uri: 'http://' + suffix })),
  ]) assert.equal((await f.start({ ...native, ...params })).status, 400);
  assert.equal(f.db.sql.exec('SELECT * FROM broker_records').length, 0);
  assert.equal(f.upstream.calls.length, 0);
  for (const port of [1, 65535]) {
    const start = await f.start({ ...native, redirect_uri: 'http://127.0.0.1:' + port + '/callback' });
    assert.equal(start.status, 200);
    const cancel = await f.consent(start, [], 'cancel');
    const url = new URL(location(cancel));
    assert.equal(url.port, String(port));
    assert.equal(url.searchParams.get('error'), 'access_denied');
  }
});

for (const [client_id, wrong] of [[check, codex], [codex, check]]) {
  test('SF5 wrong pinned client cannot consume a code, rotate, revoke or trigger replay retirement for ' + client_id, async t => {
    const f = fixture(t);
    const code = client_id === check ? await checkCode(f) : await f.code();
    assert.equal((await f.exchange(code, { client_id: wrong })).status, 400);
    assert.equal((await f.exchange(code, { client_id, redirect_uri: 'http://127.0.0.1:2/callback' })).status, 400);
    assert.equal((await f.exchange(code, { client_id, resource: issuer })).status, 400);
    const pair = await (await f.exchange(code, { client_id })).json();
    f.restart();
    const calls = f.upstream.calls.length;
    assert.equal((await f.exchange(code, { client_id: wrong })).status, 400);
    assert.equal((await f.refresh(pair.refresh_token, { client_id: wrong })).status, 400);
    assert.equal((await f.start({ client_id: wrong }, pair.access_token)).status, 400);
    assert.equal(f.upstream.calls.length, calls);
    const renewed = await (await f.refresh(pair.refresh_token, { client_id })).json();
    assert.equal((await f.refresh(pair.refresh_token, { client_id: wrong })).status, 400);
    for (const token of [pair.refresh_token, renewed.refresh_token, renewed.access_token]) {
      assert.equal((await f.revoke(token, wrong)).status, 200);
    }
    f.restart();
    assert.equal((await f.call(renewed.access_token)).status, 200);
    assert.equal((await f.refresh(pair.refresh_token, { client_id })).status, 400);
    assert.equal((await f.call(renewed.access_token)).status, 401);
  });
}

test('SF8 new pins cannot take over existing consent and disjoint replacement remains revocable', async t => {
  const f = fixture(t);
  f.options.handle = async (_, grant) => Response.json({ id: grant.clientId, lineage: grant.lineage });
  const a = await f.connect();
  const b = await connect(f);
  const get = async pair => (await f.call(pair.access_token, { 'X-Client-ID': codex })).json();
  const first = await get(a);
  const second = await get(b);
  assert.equal(first.id, codex);
  assert.equal(second.id, check);
  assert.notEqual(first.lineage, second.lineage);
  const interim = await checkCode(f, ['send'], b.access_token);
  await f.revoke(b.refresh_token, codex);
  const successor = await (await f.exchange(interim, native)).json();
  assert.deepEqual(await get(successor), second);
  assert.equal((await f.call(b.access_token)).status, 401);
  const pending = await checkCode(f, ['read'], successor.access_token);
  await f.revoke(successor.refresh_token, check);
  f.restart();
  assert.equal((await f.exchange(pending, native)).status, 400);
  assert.deepEqual(await get(a), first);
});

test('SF1 approval links and revocation receipts use only the authenticated pin', async t => {
  const f = fixture(t);
  f.options.handle = async (_, grant) => new Response(grant.approvalLink('ref'));
  f.options.approval = {
    async preview(_, grant) { assert.equal(grant.clientId, check); return '<h2>Confirm</h2>'; },
    async confirm(_, grant) { assert.equal(grant.clientId, check); return new Response('Completed.'); },
  };
  const b = await connect(f);
  const headers = { Accept: 'text/html', 'Accept-Language': 'ja-JP' };
  const link = await (await f.call(b.access_token)).text();
  const start = await f.broker.fetch(new Request(link, { headers }));
  const login = await f.consent(start);
  const page = await f.broker.fetch(f.callback(login));
  const outcome = await f.consent(page, [], 'allow', headers);
  const receipt = await f.consent(await checkReview(f, [], b.access_token), [], 'allow', headers);
  for (const response of [start, page, outcome, receipt]) {
    const html = await response.clone().text();
    assert.match(html, /Connection check/);
    assert.doesNotMatch(html, /Codex|chatgpt\.com/);
  }
  assert.equal((await f.call(b.access_token)).status, 401);
  const stale = await f.broker.fetch(new Request(link, { headers }));
  assert.doesNotMatch(await stale.text(), /Codex|Connection check/);
});

test('SF5 legacy single-client grants remain pinned and carry no authority into a new registration', async t => {
  const f = fixture(t);
  const legacy = await f.connect();
  const fresh = await connect(f);
  const vault = new Vault(f.db, f.env, f.options.audience, new Signals(f.db));
  const family = vault.read('family', vault.token(digest(legacy.access_token)).lineage);
  const next = vault.read('family', (await (await f.call(fresh.access_token)).json()).lineage);
  assert.equal(vault.token(digest(fresh.access_token)), undefined);
  assert.equal(vault.token(digest(fresh.refresh_token)), undefined);
  assert.notEqual(next.frozen[0][1], family.frozen[0][1]);
  delete family.clientId;
  const contracts = f.rights.map(({ id, revision, effect, limits, mode, scopes }) =>
    [id, digest(JSON.stringify([revision, effect, limits, mode, scopes, f.options.baseScopes]))]);
  family.policy = digest(JSON.stringify([f.policy, contracts]));
  vault.put('family', family.lineage, family, family);
  f.restart();
  assert.equal(vault.read('family', family.lineage).clientId, codex);
  assert.equal((await f.refresh(legacy.refresh_token, native)).status, 400);
  assert.equal((await f.refresh(legacy.refresh_token)).status, 200);
  next.clientId = 'https://invalid.example/unknown';
  vault.put('family', next.lineage, next, next);
  f.restart();
  assert.equal((await f.call(fresh.access_token)).status, 401);
  assert.equal(vault.read('family', next.lineage), undefined);
});

test('SF1 no implicit client for protected progress, absent request IDs or unrecognized family versions', async t => {
  const f = fixture(t);
  for (const stage of ['start', 'choices', 'review', 'confirm', 'outcome']) {
    assert.throws(() => screen({ stage, name: 'Sample', title: 'Sample', content: '' }));
  }
  const query = new URLSearchParams(auth);
  query.delete('client_id');
  assert.equal((await f.broker.fetch(new Request(issuer + '/authorize?' + query))).status, 400);
  const pair = await f.connect();
  const vault = new Vault(f.db, f.env, f.options.audience, new Signals(f.db));
  const family = vault.read('family', vault.token(digest(pair.access_token)).lineage);
  delete family.clientId;
  family.policy = 'other-policy';
  vault.put('family', family.lineage, family, family);
  f.restart();
  assert.equal(vault.read('family', family.lineage), undefined);
  assert.equal((await f.refresh(pair.refresh_token)).status, 400);
});

test('SF1 duration and local operator warning appear only for Connection check in every locale', async t => {
  const f = fixture(t);
  for (const [language, startCopy, reviewCopy] of [
    ['en', 'Only continue if you started this check.', 'Renewal cannot extend the two-hour limit.'],
    ['es', 'Continúa solo si iniciaste esta comprobación.', 'La renovación no amplía el límite de dos horas.'],
    ['ja', 'ご自身で接続確認を開始した場合のみ続行してください。', '更新しても最長 2 時間の制限は延長されません。'],
  ]) {
    const headers = { 'Accept-Language': language };
    for (const client_id of [codex, check]) {
      const start = await f.broker.fetch(new Request(issuer + '/authorize?' + new URLSearchParams({ ...auth, client_id }), { headers }));
      const intro = await start.clone().text();
      assert.equal(intro.includes('<p class="warning">' + startCopy), client_id === check);
      const choices = await f.broker.fetch(f.callback(await f.consent(start)));
      const review = await f.consent(choices, ['read'], 'allow', headers);
      assert.equal((await review.text()).includes(reviewCopy), client_id === check);
    }
  }
});

test('SF5 Connection check expires exactly two hours after exchange despite rotation and restart', async t => {
  const f = fixture(t);
  const hour = 3_600_000;
  let now = Date.now();
  t.mock.method(Date, 'now', () => now);
  const code = await checkCode(f);
  now += 30_000;
  const cutoff = now + 2 * hour;
  const first = await (await f.exchange(code, native)).json();
  const standard = await f.connect();
  const vault = new Vault(f.db, f.env, f.options.audience, new Signals(f.db));
  const { lineage } = await (await f.call(first.access_token)).json();
  const normalId = (await (await f.call(standard.access_token)).json()).lineage;
  const normal = vault.read('family', normalId);
  assert.equal(normal.absolute, now + 90 * 24 * hour);
  assert.equal(normal.expires, now + 30 * 24 * hour);
  const inspect = () => {
    const family = vault.read('family', lineage);
    assert.equal(family.clientId, check);
    assert.equal(family.absolute, cutoff);
    assert.equal(family.expires, cutoff);
    const tokens = f.db.sql.exec('SELECT kind,expires FROM broker_tokens WHERE lineage=?', lineage);
    assert.ok(tokens.some(row => row.kind === 'refresh'));
    assert.ok(tokens.every(row => row.kind === 'access' ? row.expires <= cutoff : row.expires === cutoff));
  };
  inspect();
  now += hour;
  const second = await (await f.refresh(first.refresh_token, native)).json();
  assert.equal(second.expires_in, 900);
  f.restart();
  inspect();
  now = cutoff - 25_000;
  const final = await (await f.refresh(second.refresh_token, native)).json();
  assert.equal(final.expires_in, 25);
  inspect();
  await f.db.deleteAlarm();
  await f.broker.alarm();
  assert.equal(await f.db.getAlarm(), cutoff);
  now = cutoff - 1;
  assert.equal((await f.call(final.access_token)).status, 200);
  now = cutoff;
  assert.equal((await f.call(final.access_token)).status, 401);
  const before = f.upstream.calls.length;
  assert.equal((await f.refresh(final.refresh_token, native)).status, 400);
  assert.equal(f.upstream.calls.length, before);
  await f.broker.alarm();
  assert.equal(f.db.sql.exec('SELECT * FROM broker_records WHERE lineage=?', lineage).length, 0);
  assert.equal(f.db.sql.exec('SELECT * FROM broker_tokens WHERE lineage=?', lineage).length, 0);
  f.restart();
  assert.equal((await f.refresh(final.refresh_token, native)).status, 400);
  assert.equal((await f.refresh(standard.refresh_token)).status, 200);
});
