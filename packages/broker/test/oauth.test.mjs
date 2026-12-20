import assert from 'node:assert/strict';
import { test } from 'node:test';
import { opaque } from '../src/clients.ts';
import { auth, cookie, csrf, fixture, issuer, location, other, post, resource } from './flow.mjs';

test('SF1 discovery advertises exact resource, pinned public clients, PKCE and issuer, no registration', async t => {
  const { broker } = fixture(t);
  const get = path => broker.fetch(new Request(issuer + path));
  const challenge = await get('/mcp');
  assert.equal(challenge.status, 401);
  assert.ok(challenge.headers.get('WWW-Authenticate').includes(issuer + '/.well-known/oauth-protected-resource/mcp'));
  assert.equal((await broker.fetch(new Request(resource, { headers: { Origin: 'null' } }))).status, 403);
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
  assert.ok(!server.registration_endpoint);
  assert.equal((await get('/register')).status, 404);
});

test('SF1 reject bad redirects, account hints, client, method, resource and duplicates before storage', async t => {
  const f = fixture(t);
  for (const params of [
    ...['https://localhost:4000/callback', 'http://localhost:65536/callback', 'http://localhost:0/callback',
      'http://localhost/callback', 'http://localhost:3288/callback?extra', 'http://127.0.0.1:3333/not-callback',
      'http://localhost:8@foreign.example/callback', 'http://127.0.0.1:5555/callback#fragment'].map(redirect_uri => ({ redirect_uri })),
    { client_id: auth.client_id + '/' }, { resource: resource + '/' }, { scope: 'Mail.Read' }, { state: '' },
    { code_challenge_method: 'plain' }, { code_challenge: 'short' }, { prior: 'chosen' }, { response_type: 'token' },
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
  assert.equal((await f.start({ redirect_uri: 'http://localhost:4000/callback' })).status, 200);
});

test('SF1 isolate tabs, require one-use cookie + CSRF, bind both OAuth legs', async t => {
  const f = fixture(t);
  const a = await f.start();
  const b = await f.start();
  assert.match(a.headers.get('Content-Security-Policy'), /frame-ancestors 'none'/);
  assert.match(a.headers.get('Set-Cookie'), /Secure; HttpOnly; SameSite=Lax/);
  assert.notEqual(cookie(a), cookie(b));
  assert.equal((await f.consent(a, [], 'allow', { Cookie: cookie(b) })).status, 400);
  assert.equal((await f.consent(a, [], 'allow', { Origin: 'https://foreign.example' })).status, 400);
  const login = await f.consent(a);
  assert.equal((await f.consent(a)).status, 400);
  const second = await f.consent(b);
  const callback = f.callback(login);
  const swapped = new Request(callback, { headers: { Cookie: cookie(second) } });
  assert.equal((await f.broker.fetch(swapped)).status, 400);
  assert.equal(f.upstream.calls.length, 0);
  const choices = await f.broker.fetch(callback);
  assert.equal((await f.broker.fetch(callback)).status, 400);
  const html = await choices.clone().text();
  assert.match(html, /&lt;signed&gt;/);
  assert.doesNotMatch(html, /<signed>|<input\b[^>]*\bchecked\b|forbidden/);
  assert.match(html, /administrator approval/);
  const review = await f.consent(choices, ['read', 'file']);
  assert.match(await review.clone().text(), /ReadWrite, openid/);
  const delegated = await f.consent(review);
  for (const key of ['nonce', 'state', 'code_challenge']) {
    assert.notEqual(new URL(location(login)).searchParams.get(key), new URL(location(delegated)).searchParams.get(key));
  }
  const result = await f.broker.fetch(f.callback(delegated, { oid: other }));
  assert.ok(result.status >= 400);
  assert.equal(location(result), null);
  assert.equal(f.db.sql.exec("SELECT * FROM broker_records WHERE kind='code'").length, 0);
});

test('SF2 membership invitation, tenant and permission choices fail closed', async t => {
  const f = fixture(t);
  for (const claims of [{ oid: crypto.randomUUID() }, { tid: crypto.randomUUID() }, { acct: 1 }]) {
    const result = await f.choices(undefined, claims);
    assert.ok(result.status >= 400);
    assert.doesNotMatch(await result.text(), /signed|ReadWrite/);
  }
  for (const choices of [['read', 'read'], ['unknown'], ['pending'], ['forbidden']]) {
    assert.equal((await f.review(choices)).status, 400);
  }
  const empty = await f.consent(await f.review([]));
  assert.equal(new URL(location(empty)).searchParams.get('error'), 'access_denied');
  const cancel = await f.consent(await f.start(), [], 'cancel');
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
  const page = await f.start();
  const request = post(issuer + '/oauth/consent',
    [['csrf', await csrf(page)], ['decision', 'allow'], ['decision', 'cancel']], { Cookie: cookie(page), Origin: issuer });
  assert.equal((await f.broker.fetch(request)).status, 400);
  for (let i = 1; i < 192; i++) assert.equal((await f.start()).status, 200);
  assert.equal((await f.start()).status, 400);
  assert.equal(f.db.sql.exec('SELECT * FROM broker_records').length, 192);
  assert.equal(f.upstream.calls.length, 0);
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
  const callback = f.callback(await f.consent(await f.start()));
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
  f.options.handle = async (_request, grant) => new Response(grant.approvalLink('specific'));
  f.options.approval = {
    async preview() { return '<h2>Preview</h2>'; },
    async confirm() { return new Response('Completed.'); },
  };
  const authenticated = await f.choices();
  const identity = await f.consent(await f.start());
  for (let i = 1; i < 192; i++) assert.equal((await f.start()).status, 200);
  const calls = f.upstream.calls.length;
  for (let i = 0; i < 3; ++i) assert.equal((await f.start()).status, 400);
  assert.equal(f.upstream.calls.length, calls);
  f.restart();
  const review = await f.consent(authenticated, ['read']);
  const delegated = await f.consent(review);
  const callback = await f.broker.fetch(f.callback(delegated));
  const token = await f.exchange(new URL(location(callback)).searchParams.get('code'));
  assert.equal(token.status, 200);
  const fresh = await token.json();
  assert.equal((await f.refresh(fresh.refresh_token)).status, 200);
  const link = await (await f.call(pair.access_token)).text();
  const login = await f.consent(await f.broker.fetch(new Request(link)));
  const approval = await f.broker.fetch(f.callback(login));
  assert.equal(await (await f.consent(approval)).text(), 'Completed.');
  assert.equal((await f.start({}, pair.access_token)).status, 200);
  assert.equal((await f.start()).status, 400);
  assert.equal((await f.broker.fetch(f.callback(identity))).status, 200);
  assert.equal((await f.start()).status, 200);
  for (let i = 2; i < 64; ++i) assert.equal((await f.call(pair.access_token)).status, 200);
  assert.equal(f.db.sql.exec("SELECT count(*) AS n FROM broker_records WHERE kind!='family'").one().n, 256);
  assert.equal((await f.call(pair.access_token)).status, 400);
  assert.equal((await f.start()).status, 400);
});

test('SF1 a provider decline or failed exchange expires only the bound callback cookie', async t => {
  const f = fixture(t);
  const otherLogin = await f.consent(await f.start());
  for (const stage of ['identity', 'delegated', 'token']) {
    const login = await f.consent(stage === 'delegated' ? await f.review(['read']) : await f.start());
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
