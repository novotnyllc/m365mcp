import assert from 'node:assert/strict';
import { test } from 'node:test';
import { opaque } from '../src/clients.ts';
import { apps, auth, cookie, csrf, fixture, issuer, location, other, post, resource } from './flow.mjs';

test('SF1 discovery advertises exact resource, public clients, PKCE, issuer and registration', async t => {
  const { broker } = fixture(t);
  const get = path => broker.fetch(new Request(issuer + path));
  const challenge = await get('/mcp');
  assert.equal(challenge.status, 401);
  assert.ok(challenge.headers.get('WWW-Authenticate').includes(issuer + '/.well-known/oauth-protected-resource/mcp'));
  assert.equal((await broker.fetch(new Request(resource, { headers: { Origin: 'null' } }))).status, 401);
  const metadata = await (await get('/.well-known/oauth-protected-resource/mcp')).json();
  assert.equal(metadata.resource, resource);
  assert.deepEqual(metadata.authorization_servers, [issuer]);
  const server = await (await get('/.well-known/oauth-authorization-server')).json();
  assert.equal(server.issuer, issuer);
  assert.equal(server.authorization_response_iss_parameter_supported, true);
  assert.equal(server.client_id_metadata_document_supported, true);
  assert.deepEqual(server.token_endpoint_auth_methods_supported, ['none']);
  assert.deepEqual(server.code_challenge_methods_supported, ['S256']);
  assert.equal(server.revocation_endpoint, issuer + '/revoke');
  assert.equal(server.registration_endpoint, issuer + '/register');
  assert.equal((await get('/register')).status, 400);
});

test('SF1 reject bad redirects, client, method, resource and duplicates before storage', async t => {
  const f = fixture(t);
  for (const params of [
    ...['https://localhost:4000/callback', 'http://localhost:65536/callback', 'http://localhost:0/callback',
      'http://localhost:3288/callback?extra', 'http://127.0.0.1:3333/not-callback',
      'http://localhost:8@foreign.example/callback', 'http://127.0.0.1:5555/callback#fragment'].map(redirect_uri => ({ redirect_uri })),
    { client_id: auth.client_id + '/' }, { resource: resource + '/' }, { scope: 'Mail.Read' }, { state: '' },
    { code_challenge_method: 'plain' }, { code_challenge: 'short' }, { response_type: 'token' },
  ]) {
    const result = await f.start(params);
    assert.equal(result.status, 400);
    assert.equal(location(result), null);
  }
  const query = new URLSearchParams(auth);
  query.append('state', 'second');
  assert.equal((await f.broker.fetch(new Request(issuer + '/authorize?' + query))).status, 400);
  assert.equal(f.db.sql.exec('SELECT * FROM broker_records').length, 0);
  assert.equal(f.upstream.calls.length, 0);
  assert.equal((await f.start({ redirect_uri: 'http://localhost:4000/callback' })).status, 303);
});

test('SF1 isolate tabs, require one-use cookie + CSRF, bind both OAuth legs', async t => {
  const f = fixture(t);
  const a = await f.start();
  const b = await f.start();
  assert.match(a.headers.get('Content-Security-Policy'), /frame-ancestors 'none'/);
  assert.match(a.headers.get('Set-Cookie'), /Secure; HttpOnly; SameSite=Lax/);
  assert.notEqual(cookie(a), cookie(b));
  const login = a;
  const second = b;
  const callback = f.callback(login);
  const swapped = new Request(callback, { headers: { Cookie: cookie(second) } });
  assert.equal((await f.broker.fetch(swapped)).status, 400);
  assert.equal(f.upstream.calls.length, 0);
  const choices = await f.broker.fetch(callback);
  assert.equal((await f.broker.fetch(callback)).status, 400);
  const html = await choices.clone().text();
  assert.match(html, /&lt;signed&gt;/);
  assert.doesNotMatch(html, /<signed>|forbidden/);
  assert.equal((await f.consent(choices, 'read', 'allow', { Cookie: cookie(b) })).status, 400);
  assert.equal((await f.consent(choices, 'read', 'allow', { Origin: 'https://foreign.example' })).status, 400);
  const delegated = await f.consent(choices, 'files');
  assert.equal((await f.consent(choices, 'files')).status, 400);
  assert.equal(new URL(location(login)).searchParams.get('client_id'), apps.read);
  assert.equal(new URL(location(delegated)).searchParams.get('client_id'), apps.files);
  assert.equal(new URL(location(delegated)).searchParams.get('scope'), f.options.audience + '/Mail.Read ' + f.options.audience + '/Files.Read openid profile offline_access');
  for (const key of ['nonce', 'state', 'code_challenge']) {
    assert.notEqual(new URL(location(login)).searchParams.get(key), new URL(location(delegated)).searchParams.get(key));
  }
  const result = await f.broker.fetch(f.callback(delegated, { oid: other }));
  assert.ok(result.status >= 400);
  assert.equal(location(result), null);
  assert.equal(f.db.sql.exec("SELECT * FROM broker_records WHERE kind='code'").length, 0);
});

test('SF2 membership invitation, tenant and level choices fail closed', async t => {
  const f = fixture(t);
  for (const claims of [{ oid: crypto.randomUUID() }, { tid: crypto.randomUUID() }, { acct: 1 }]) {
    const result = await f.choices(claims);
    assert.ok(result.status >= 400);
    assert.doesNotMatch(await result.text(), /signed|ReadWrite/);
  }
  f.tenant.scopes = ['Mail.Read', 'Files.Read'];
  f.restart();
  assert.doesNotMatch(await (await f.choices()).text(), /value="send"/);
  // Repeated, missing, unknown and unavailable levels, an application ID and the retired field.
  for (const level of [['read', 'files'], ['read', 'read'], 'unknown', 'send', apps.read, 'Mail.Read']) {
    const result = await f.select(level);
    assert.equal(result.status, 400);
    assert.equal(location(result), null);
  }
  // Nothing chosen shows the page again, once, with a new form.
  const first = await f.choices();
  const again = await f.consent(first, []);
  assert.equal(again.status, 200);
  assert.match(await again.clone().text(), /Nothing chosen/);
  assert.equal((await f.consent(first, 'read')).status, 400);
  assert.equal((await f.consent(again, 'read')).status, 303);
  const cancel = await f.consent(await f.choices(), [], 'cancel');
  assert.equal(new URL(location(cancel)).searchParams.get('error'), 'access_denied');
  assert.equal(new URL(location(cancel)).searchParams.get('state'), auth.state);
  assert.equal(new URL(location(cancel)).searchParams.get('iss'), issuer);
});

test('SF5 failed code proof is harmless, proven replay revokes the winner', async t => {
  const f = fixture(t);
  const code = await f.code();
  for (const input of [{ resource: issuer }, { client_id: 'other' }, { redirect_uri: 'http://localhost:2/callback' },
    { code_verifier: opaque() }]) assert.equal((await f.exchange(code, input)).status, 400);
  const result = await f.exchange(code);
  assert.equal(result.status, 200);
  const grant = await result.json();
  assert.equal(grant.scope, 'mcp');
  assert.equal(grant.expires_in, 900);
  assert.equal((await f.exchange(code, { code_verifier: opaque() })).status, 400);
  assert.equal((await f.call(grant.access_token)).status, 200);
  assert.equal((await f.exchange(code)).status, 400);
  f.restart();
  assert.equal((await f.call(grant.access_token)).status, 401);
  assert.equal((await f.refresh(grant.refresh_token)).status, 400);
});

test('SF7 admission bounded before serving additional forms and duplicate POST parameters rejected', async t => {
  const f = fixture(t);
  const page = await f.choices();
  const request = post(issuer + '/oauth/consent',
    [['csrf', await csrf(page)], ['decision', 'allow'], ['decision', 'cancel']], { Cookie: cookie(page), Origin: issuer });
  assert.equal((await f.broker.fetch(request)).status, 400);
  await f.consent(page, 'read', 'cancel');
  for (let i = 0; i < 192; i++) assert.equal((await f.start()).status, 303);
  assert.equal((await f.start()).status, 400);
  assert.equal(f.db.sql.exec('SELECT * FROM broker_records').length, 192);
  assert.equal(f.upstream.calls.length, 1);
});

test('M1 a revoked handler returns the standard challenge, malformed live requests stay 400', async t => {
  const f = fixture(t);
  const grant = await f.connect();
  const challenge = (await f.broker.fetch(new Request(resource))).headers.get('WWW-Authenticate');
  const malformed = await f.call(grant.access_token, { 'MCP-Session-Id': 'unsupported' });
  assert.equal(malformed.status, 400);
  assert.equal(malformed.headers.get('WWW-Authenticate'), null);
  const started = Promise.withResolvers();
  const release = Promise.withResolvers();
  f.options.handle = async (_request, context) => {
    started.resolve();
    await release.promise;
    context.recheck();
    return new Response('private');
  };
  const pending = f.call(grant.access_token);
  await started.promise;
  await f.revoke(grant.access_token);
  release.resolve();
  const result = await pending;
  assert.equal(result.status, 401);
  assert.equal(result.headers.get('WWW-Authenticate'), challenge);
  assert.equal(await result.text(), '');
});

test('Administrator returns show static instructions without exercising the user session or storage', async t => {
  const f = fixture(t);
  const callback = f.callback(await f.start());
  const sql = t.mock.method(f.db.sql, 'exec');
  const fields = { admin_consent: 'True', tenant: crypto.randomUUID(), state: 'admin.' + opaque() };
  const send = (params, method = 'GET') => f.broker.fetch(new Request(issuer + '/oauth/callback?' + params, {
    method, headers: callback.headers,
  }));
  const messages = new Set();
  for (const scope of [undefined, 'https://graph.microsoft.com/.default', 'api://fixture/Read api://fixture/Write']) {
    const params = new URLSearchParams(fields);
    if (scope) params.set('scope', scope);
    const response = await send(params);
    assert.equal(response.status, 200);
    assert.match(response.headers.get('Content-Type'), /^text\/plain/);
    assert.match(response.headers.get('Cache-Control'), /no-store/);
    assert.equal(response.headers.get('Set-Cookie'), null);
    assert.equal(location(response), null);
    const text = await response.text();
    assert.match(text, /operator/i);
    assert.match(text, /verify.*Microsoft/i);
    assert.ok(!text.includes(fields.tenant) && !text.includes(fields.state));
    messages.add(text);
  }
  assert.equal(messages.size, 1);
  const normal = new URL(callback.url).searchParams;
  for (const input of [
    { admin_consent: 'true' }, { tenant: 'organizations' }, { tenant: '' }, { state: opaque() },
    { state: 'admin.' + opaque() + '=' }, { state: fields.state.slice(0, -1) },
    { state: 'admin.' + '+'.repeat(43) }, { state: normal.get('state') }, { code: normal.get('code') },
    { error: 'consent_required' }, { iss: issuer }, { session_state: opaque() }, { scope: '' },
  ]) {
    assert.equal((await send(new URLSearchParams({ ...fields, ...input }))).status, 400);
  }
  for (const name of [...Object.keys(fields), 'scope']) {
    const duplicate = new URLSearchParams({ ...fields, scope: 'Read' });
    duplicate.append(name, duplicate.get(name));
    assert.equal((await send(duplicate)).status, 400);
  }
  assert.equal((await send(new URLSearchParams(fields), 'POST')).status, 400);
  assert.equal((await send(new URLSearchParams({ ...fields, ...Object.fromEntries(normal) }))).status, 400);
  assert.equal(sql.mock.callCount(), 0);
  assert.equal(f.upstream.calls.length, 0);
  assert.equal((await f.broker.fetch(callback)).status, 200);
  assert.equal((await f.broker.fetch(callback)).status, 400);
});

test('SF7 a saturated public pool cannot consume the slots reserved for authenticated work', async t => {
  const f = fixture(t);
  const pair = await f.connect();
  const authenticated = await f.choices();
  const identity = await f.start();
  for (let i = 1; i < 192; i++) assert.equal((await f.start()).status, 303);
  const calls = f.upstream.calls.length;
  for (let i = 0; i < 3; ++i) assert.equal((await f.start()).status, 400);
  assert.equal(f.upstream.calls.length, calls);
  f.restart();
  const delegated = await f.consent(authenticated, 'read');
  const callback = await f.broker.fetch(f.callback(delegated));
  const token = await f.exchange(new URL(location(callback)).searchParams.get('code'));
  assert.equal(token.status, 200);
  const fresh = await token.json();
  assert.equal((await f.refresh(fresh.refresh_token)).status, 200);
  assert.equal((await f.call(pair.access_token)).status, 200);
  assert.equal((await f.start()).status, 400);
  assert.equal((await f.broker.fetch(f.callback(identity))).status, 200);
  assert.equal((await f.start()).status, 303);
  assert.equal((await f.start()).status, 400);
  assert.equal(f.db.sql.exec("SELECT count(*) AS n FROM broker_records WHERE kind!='family'").one().n, 193);
});

test('SF7 one source cannot hold the public slots, and its address is not stored', async t => {
  const f = fixture(t);
  const from = (address, headers) => f.broker.fetch(new Request(issuer + '/authorize?' + new URLSearchParams(auth), {
    headers: { 'CF-Connecting-IP': address, ...headers },
  }));
  const first = await from('192.0.2.10');
  for (let i = 1; i < 16; i++) assert.equal((await from('192.0.2.10')).status, 303);
  assert.equal((await from('192.0.2.10', { 'X-Forwarded-For': '192.0.2.99' })).status, 400);
  assert.equal((await from('192.0.2.20')).status, 303);
  assert.doesNotMatch(JSON.stringify(f.db.sql.exec('SELECT * FROM broker_records')), /192\.0\.2/);
  // The limit outlives a restart, and an identified person no longer counts against it.
  f.restart();
  assert.equal((await f.broker.fetch(f.callback(first))).status, 200);
  assert.equal((await from('192.0.2.10')).status, 303);
  assert.equal((await from('192.0.2.10')).status, 400);
  for (let i = 0; i < 16; i++) assert.equal((await from(`2001:db8:0:${i}::1`)).status, 303);
  assert.equal((await from('2001:DB8::ffff:0:0:1')).status, 400);
  assert.equal((await from('2001:db8:1::1')).status, 303);
  // 16, 1, 16 and 1 so far. The total still applies to new sources.
  for (let i = 34; i < 192; i++) assert.equal((await from('198.51.100.' + i)).status, 303);
  assert.equal((await from('203.0.113.1')).status, 400);
});

test('SF7 addresses that cannot be read share one count', async t => {
  const f = fixture(t);
  const from = address => f.broker.fetch(new Request(issuer + '/authorize?' + new URLSearchParams(auth), { headers: { 'CF-Connecting-IP': address } }));
  for (let i = 0; i < 16; i++) assert.equal((await from('192.0.2.10:' + (5000 + i))).status, 303);
  for (const address of ['fe80::1%eth0', '192.0.2.10, 192.0.2.11', '2001:db8::1, 192.0.2.10', '::g', 'unknown', '',
    '1.2.3.4.5', '999', '1..2', '.', '256.1.1.1', '01.2.3.4', ']@a1.example/[', ']@[2001:db8:7::]/[', '::1]/x?[']) {
    assert.equal((await from(address)).status, 400, address);
  }
  assert.equal((await from('192.0.2.10')).status, 303);
});

test('SF7 one source cannot hold every client metadata read', async t => {
  const f = fixture(t);
  const slow = 'https://slow.example/client.json';
  const gate = Promise.withResolvers();
  let reads = 0;
  f.upstream.documents[slow] = () => { reads++; return gate.promise; };
  const from = (address, params) => f.broker.fetch(new Request(issuer + '/authorize?' + new URLSearchParams({ ...auth, ...params }), {
    headers: address ? { 'CF-Connecting-IP': address } : {},
  }));
  const held = Array.from({ length: 16 }, () => from('192.0.2.10', { client_id: slow }));
  assert.equal((await from('192.0.2.20')).status, 303);
  assert.equal(reads, 2);
  // Without an address only the total applies.
  held.push(...Array.from({ length: 14 }, () => from(undefined, { client_id: slow })));
  assert.equal((await from('192.0.2.20')).status, 400);
  assert.equal(reads, 16);
  gate.resolve(new Response(null, { status: 500 }));
  assert.ok((await Promise.all(held)).every(response => response.status === 400));
  assert.equal((await from('192.0.2.10')).status, 303);
});

test('SF1 only a page the person opened starts a sign-in', async t => {
  const f = fixture(t);
  const load = (dest, headers) => f.broker.fetch(new Request(issuer + '/authorize?' + new URLSearchParams(auth), { headers: { 'Sec-Fetch-Dest': dest, ...headers } }));
  for (const dest of ['image', 'iframe', 'empty', 'script']) assert.equal((await load(dest)).status, 400, dest);
  for (const purpose of ['prefetch', 'prefetch;prerender']) assert.equal((await load('document', { 'Sec-Purpose': purpose })).status, 400, purpose);
  assert.equal(globalThis.fetch.mock.callCount(), 0);
  assert.equal(f.db.sql.exec('SELECT * FROM broker_records').length, 0);
  assert.equal((await load('document')).status, 303);
});

test('SF7 total admission remains bounded even for authenticated sign-ins', async t => {
  const f = fixture(t);
  f.db.sql.exec(`WITH RECURSIVE forms(i) AS (SELECT 1 UNION ALL SELECT i+1 FROM forms WHERE i<255)
    INSERT INTO broker_records (id, kind, subject, expires) SELECT i, 'browser', 'invited', ? FROM forms`, Date.now() + 10000);
  assert.equal((await f.choices()).status, 200);
  assert.equal((await f.start()).status, 400);
  assert.equal(f.db.sql.exec("SELECT count(*) AS n FROM broker_records").one().n, 256);
});

test('SF1 a provider decline or failed exchange expires only the bound callback cookie', async t => {
  const f = fixture(t);
  const otherLogin = await f.start();
  for (const stage of ['identity', 'delegated', 'token']) {
    const login = stage === 'delegated' ? await f.select('read') : await f.start();
    const callback = f.callback(login);
    const url = new URL(callback.url);
    if (stage !== 'token') {
      url.searchParams.delete('code');
      url.searchParams.set('error', 'access_denied');
    } else f.upstream.status = 503;
    const send = Cookie => f.broker.fetch(new Request(url, { headers: { Cookie, Accept: 'text/html' } }));
    const wrong = await send(cookie(otherLogin));
    assert.equal(wrong.status, 400);
    assert.deepEqual(wrong.headers.getSetCookie(), []);
    const result = await send(cookie(otherLogin) + '; ' + cookie(login));
    assert.equal(result.status, stage === 'token' ? 503 : 303);
    assert.deepEqual(result.headers.getSetCookie(), [
      cookie(login).split('=')[0] + '=; Path=/; Max-Age=0; Secure; HttpOnly; SameSite=Lax',
    ]);
    assert.deepEqual((await send(cookie(login))).headers.getSetCookie(), []);
  }
  f.upstream.status = 200;
  assert.equal((await f.broker.fetch(f.callback(otherLogin))).status, 200);
});
