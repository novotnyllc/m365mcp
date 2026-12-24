import assert from 'node:assert/strict';
import test from 'node:test';
import { auth, fixture, issuer, location, post } from './flow.mjs';

const google = 'user_bound_custom-mcp-0123456789abcdef01234567';
// Shapes published by each client.
const documents = [
  { client_id: 'https://accountlinking.google.com/clientidmetadata/user_bound_provider/' + google, client_name: 'Google',
    redirect_uris: ['https://oauth-redirect-test.googleusercontent.com/r/' + google, 'https://oauth-redirect.googleusercontent.com/r/' + google] },
  { client_id: 'https://claude.ai/oauth/mcp-oauth-client-metadata', client_name: 'Claude', redirect_uris: ['https://claude.ai/api/mcp/auth_callback'] },
  { client_id: 'https://vscode.dev/oauth/client-metadata.json', client_name: 'Visual Studio Code',
    redirect_uris: ['http://127.0.0.1:33418/', 'https://vscode.dev/redirect'] },
];
const counts = f => Object.fromEntries(f.db.sql.exec('SELECT * FROM broker_signals').toArray().map(r => [r.reason, r.total]));
const register = (f, body, type = 'application/json') => f.broker.fetch(new Request(issuer + '/register', {
  method: 'POST', headers: { 'Content-Type': type }, body: typeof body === 'string' ? body : JSON.stringify(body),
}));

async function lifecycle(f, client_id, redirect_uri, shown) {
  const login = await f.start({ client_id, redirect_uri, prompt: 'consent' });
  assert.equal(login.status, 303);
  const page = await f.broker.fetch(f.callback(login));
  const html = (await page.clone().text()).replace(/\s+/g, ' ');
  assert.ok(html.includes('<strong><bdi dir="ltr">' + shown.destination + '</bdi></strong> <code dir="ltr">' + redirect_uri + '</code>'));
  assert.ok(html.includes('<dt>Name supplied by the app</dt><dd><bdi>' + shown.name + '</bdi></dd>'));
  assert.equal(/<dt>App information from<\/dt><dd><bdi dir="ltr">([^<]+)/.exec(html)?.[1], shown.host);
  assert.equal(/A local app on this device|Your device chooses/.exec(html)?.[0], shown.note);
  // form-action would also block redirects made by the client's own callback.
  assert.doesNotMatch(page.headers.get('Content-Security-Policy'), /form-action/);
  const back = location(await f.broker.fetch(f.callback(await f.consent(page, 'read'))));
  assert.ok(back.startsWith(redirect_uri + (redirect_uri.includes('?') ? '&' : '?')));
  const params = new URL(back).searchParams;
  assert.equal(params.get('state'), auth.state);
  const response = await f.exchange(params.get('code'), { client_id, redirect_uri });
  assert.equal(response.status, 200);
  const first = await response.json();
  assert.equal((await f.call(first.access_token)).status, 200);
  assert.equal((await f.refresh(first.refresh_token)).status, 400);
  f.restart();
  const next = await (await f.refresh(first.refresh_token, { client_id })).json();
  assert.equal((await f.call(next.access_token)).status, 200);
  await f.revoke(next.access_token);
  assert.equal((await f.call(next.access_token)).status, 200);
  await f.revoke(next.access_token, client_id);
  assert.equal((await f.call(next.access_token)).status, 401);
}

for (const document of documents) {
  test(document.client_name + ' connects, renews and revokes from its published metadata', async t => {
    const f = fixture(t);
    f.upstream.documents[document.client_id] = document;
    await lifecycle(f, document.client_id, document.redirect_uris.at(-1),
      { name: document.client_name, host: new URL(document.client_id).host, destination: new URL(document.redirect_uris.at(-1)).host });
  });
}

test('A client without published metadata registers itself, including with an app scheme', async t => {
  const f = fixture(t);
  const redirect_uris = ['cursor://anysphere.cursor-mcp/oauth/callback', 'com.example.app:/oauth', 'http://localhost:9000/cb?x=1'];
  const response = await register(f, { client_name: 'Cursor', redirect_uris, token_endpoint_auth_method: 'client_secret_basic' });
  assert.equal(response.status, 201);
  const { client_id, ...rest } = await response.json();
  assert.equal(rest.token_endpoint_auth_method, 'none');
  assert.deepEqual(rest.redirect_uris, redirect_uris);
  assert.equal(f.db.sql.exec('SELECT * FROM broker_records').length, 0);
  f.restart();
  assert.equal((await f.start({ client_id, redirect_uri: redirect_uris[1] })).status, 303);
  assert.equal((await f.start({ client_id, redirect_uri: 'http://localhost:9111/cb?x=1' })).status, 303);
  assert.equal((await f.start({ client_id, redirect_uri: 'https://evil.example/' })).status, 400);
  assert.equal((await f.start({ client_id: client_id.slice(0, -12) + 'AAAAAAAAAAAA', redirect_uri: redirect_uris[0] })).status, 400);
  await lifecycle(f, client_id, redirect_uris[0], { name: 'Cursor', destination: 'cursor:', note: 'Your device chooses' });
  await lifecycle(f, client_id, redirect_uris[2], { name: 'Cursor', destination: 'localhost:9000', note: 'A local app on this device' });
});

test('Registration refuses unsafe return addresses and malformed bodies', async t => {
  const f = fixture(t);
  for (const uri of ['http://evil.example/cb', 'javascript://x/%0aalert(1)', 'data:text/html,x', 'https://a.example/#x',
    'https://u:p@a.example/', 'https://a.example/?code=1', 'https://a.example/\\\\x', 'https://a.example/ x', '/cb', 'https:/a.example/cb', 'https:///a.example/cb', 'http:/localhost:1/cb']) {
    const response = await register(f, { redirect_uris: [uri] });
    assert.equal(response.status, 400, uri);
    assert.equal((await response.json()).error, 'invalid_redirect_uri');
  }
  for (const response of [await register(f, '{'), await register(f, 'null'), await register(f, {}, 'text/plain'),
    await register(f, { redirect_uris: ['https://a.example/' + 'x'.repeat(5000)] })]) {
    assert.equal(response.status, 400);
    assert.equal((await response.json()).error, 'invalid_client_metadata');
  }
});

test('A published client must name itself, and every rejection has a visible reason', async t => {
  const f = fixture(t);
  const client_id = 'https://app.example/client.json';
  const redirect_uri = 'https://app.example/cb';
  const good = { client_id, client_name: '<b>Codex (chatgpt.com)</b>', redirect_uris: [redirect_uri] };
  const start = async (document, params) => {
    f.upstream.documents[client_id] = document;
    return f.start({ client_id, redirect_uri, ...params });
  };
  const page = await f.broker.fetch(f.callback(await start(good)));
  const html = await page.text();
  assert.ok(html.includes('&lt;b&gt;Codex chatgpt.com&lt;/b&gt;</bdi>') && !html.includes('<b>Codex'));
  for (const document of [{ ...good, client_id: client_id + '?' }, { client_id }, () => new Response('missing', { status: 404 }),
    () => new Response(JSON.stringify(good), { headers: { 'Content-Type': 'text/html' } }),
    () => Response.json({ ...good, extra: 'x'.repeat(20000) }), () => { throw new TypeError('redirected'); }]) {
    const response = await start(document);
    assert.equal(response.status, 400);
    assert.equal((await response.json()).error, 'unauthorized_client');
  }
  for (const id of ['http://app.example/c', 'https://app.example/', 'https://127.0.0.1/c', 'https://localhost/c', 'https://[::1]/c',
    'https://app.example:8443/c', 'https://app.example/a/../c', issuer + '/authorize', 'my-app']) {
    assert.equal((await (await f.start({ client_id: id, redirect_uri })).json()).error, 'unauthorized_client', id);
  }
  assert.equal((await (await start(good, { redirect_uri: redirect_uri + '/x' })).json()).error, 'invalid_request');
  assert.equal((await start(good, { code_challenge_method: 'plain' })).status, 400);
  assert.deepEqual(counts(f), { client: 15, redirect: 1, client_request: 1 });
  const failure = await f.broker.fetch(new Request(issuer + '/authorize?' + new URLSearchParams({ ...auth, client_id: 'my-app' }),
    { headers: { Accept: 'text/html' } }));
  assert.match(await failure.text(), /We couldn’t verify this app/);
});

test('Return addresses match as the client wrote them, with any loopback port', async t => {
  const f = fixture(t);
  const register1 = async uri => (await (await register(f, { redirect_uris: [uri] })).json()).client_id;
  for (const [registered, uri, status] of [
    ['http://localhost:3333', 'http://localhost:3333', 303], ['http://localhost:3333', 'http://localhost:5555', 303],
    ['http://localhost:3333/', 'http://localhost/', 303], ['http://localhost:3333/', 'http://127.0.0.1:3333/', 400],
    ['https://client.example:443/oauth', 'https://client.example:443/oauth', 303],
    ['https://client.example:443/oauth', 'https://client.example/oauth', 400],
    ['http://LOCALHOST:3333/cb', 'http://LOCALHOST:4444/cb', 303],
    ['https://client.example/a', 'https://client.example/b/../a', 400],
  ]) assert.equal((await f.start({ client_id: await register1(registered), redirect_uri: uri })).status, status, uri);
  await lifecycle(f, await register1('http://localhost:3333'), 'http://localhost:3333', { name: 'Name unavailable', destination: 'localhost:3333', note: 'A local app on this device' });
});

test('Browser clients can use the public and bearer endpoints from any origin, but not the consent form', async t => {
  const f = fixture(t);
  const headers = { Origin: 'http://localhost:6274' };
  const send = (path, init) => f.broker.fetch(new Request(issuer + path, { ...init, headers: { ...headers, ...init?.headers } }));
  for (const path of ['/mcp', '/token', '/register', '/.well-known/oauth-authorization-server']) {
    const preflight = await send(path, { method: 'OPTIONS' });
    assert.equal(preflight.status, 204);
    assert.equal(preflight.headers.get('Access-Control-Allow-Origin'), '*');
    assert.match(preflight.headers.get('Access-Control-Allow-Headers'), /Authorization/);
    assert.equal(preflight.headers.get('Access-Control-Allow-Credentials'), null);
  }
  const challenge = await send('/mcp', { method: 'POST' });
  assert.equal(challenge.status, 401);
  assert.match(challenge.headers.get('Access-Control-Expose-Headers'), /WWW-Authenticate/);
  const { access_token } = await f.connect();
  assert.equal((await f.call(access_token, headers)).status, 200);
  for (const path of ['/authorize', '/oauth/consent', '/oauth/callback']) {
    const response = await send(path, { method: 'OPTIONS' });
    assert.equal(response.status, 400);
    assert.equal(response.headers.get('Access-Control-Allow-Origin'), null);
  }
  assert.equal((await f.consent(await f.choices(), 'read', 'allow', headers)).status, 400);
  await f.exchange('x', { grant_type: 'password' });
  assert.equal((await send('/token?x=1', { method: 'POST' })).status, 400);
  assert.deepEqual(counts(f), { callback_binding: 1, client_request: 3, consent: 2 });
});

test('The timeline shows where a sign-in stopped without identifying anyone', async t => {
  const f = fixture(t);
  const page = await f.choices();
  assert.equal((await f.consent(page, 'read')).status, 303);
  const again = await f.consent(page, 'read', 'allow', { Accept: 'text/html' });
  assert.equal(again.status, 400);
  assert.doesNotMatch(await again.text(), /invalid_request|<code>/);
  await f.call('x'.repeat(43));
  const rows = f.db.sql.exec('SELECT step,status,reason FROM broker_attempts ORDER BY id').toArray();
  assert.deepEqual(rows.map(({ step, status, reason }) => [step, status, reason]), [
    ['/authorize', 303, null], ['/oauth/callback', 200, null], ['/oauth/consent', 303, null],
    ['/oauth/consent', 400, 'spent'], ['/mcp', 401, 'stale'],
  ]);
  await f.broker.fetch(new Request(issuer + '/mcp', { method: 'POST' }));
  await f.exchange('x', { client_id: '' });
  await f.exchange('x', { grant_type: 'password' });
  await f.start({ admin_consent: 'False' });
  const last = f.db.sql.exec('SELECT step,status,reason FROM broker_attempts ORDER BY id DESC LIMIT 4').toArray();
  assert.deepEqual(last.map(({ step, status, reason }) => [step, status, reason]), [
    ['/authorize', 303, null], ['/token', 400, 'client_request'], ['/token', 400, 'client'], ['/mcp', 401, 'no_bearer'],
  ]);
  for (let i = 0; i < 200; i++) {
    if (i === 60) f.restart();
    await f.call('x'.repeat(43));
  }
  assert.equal(f.db.sql.exec('SELECT * FROM broker_attempts').toArray().length, 120);
});

test('Timeline rows schedule their own removal after seven days', async t => {
  const f = fixture(t);
  let now = Date.now();
  t.mock.method(Date, 'now', () => now);
  assert.equal((await register(f, { redirect_uris: ['https://a.example/cb'] })).status, 201);
  const rows = () => f.db.sql.exec('SELECT * FROM broker_attempts').toArray().length;
  assert.equal(rows(), 1);
  await new Promise(setImmediate);
  const alarm = await f.db.getAlarm();
  assert.ok(alarm > now + 5 * 86_400_000 && alarm <= now + 7 * 86_400_000);
  now = alarm;
  await f.db.deleteAlarm();
  await f.broker.alarm();
  assert.equal(rows(), 0);
  assert.equal(await f.db.getAlarm(), null);
});

test('A response never waits for timeline scheduling after its final grant check', async t => {
  const f = fixture(t);
  const { refresh_token } = await f.connect();
  await new Promise(setImmediate);
  let scheduled = false;
  const transaction = f.db.transaction.bind(f.db);
  f.db.transaction = async work => { await new Promise(r => setTimeout(r, 30)); scheduled = true; return transaction(work); };
  const response = await f.refresh(refresh_token);
  assert.equal(scheduled, false);
  assert.equal(response.status, 200);
  assert.equal((await f.call((await response.json()).access_token)).status, 200);
});

test('Every address describes itself and shares one server', async t => {
  const f = fixture(t);
  const get = async path => f.broker.fetch(new Request(issuer + path));
  const metadata = '/.well-known/oauth-protected-resource';
  assert.equal((await (await get(metadata)).json()).resource, issuer + '/mcp');
  for (const path of ['/mcp', '/mcp/v2', '/mcp/org']) {
    const resource = issuer + path;
    const refused = await get(path);
    assert.equal(refused.status, 401);
    assert.ok(refused.headers.get('WWW-Authenticate').includes('"' + issuer + metadata + path + '"'));
    assert.equal((await (await get(metadata + path)).json()).resource, resource);
    const page = await f.broker.fetch(f.callback(await f.start({ resource })));
    const back = new URL(location(await f.broker.fetch(f.callback(await f.consent(page, 'read')))));
    const response = await f.exchange(back.searchParams.get('code'), { resource });
    assert.equal(response.status, 200);
    const { access_token, refresh_token } = await response.json();
    const call = () => f.broker.fetch(new Request(resource, { method: 'POST', headers: { Authorization: 'Bearer ' + access_token } }));
    assert.equal((await call()).status, 200);
    await f.broker.fetch(post(issuer + '/revoke', { client_id: auth.client_id, token: refresh_token, resource }));
    assert.equal((await call()).status, 401);
  }
  assert.equal((await f.start({ resource: issuer + '/mcp/v3' })).status, 400);
  assert.equal((await get('/mcp/v3')).status, 404);
  const steps = f.db.sql.exec("SELECT DISTINCT step FROM broker_attempts WHERE step LIKE '/mcp%'").toArray();
  assert.deepEqual(steps.map(row => row.step), ['/mcp']);
});

test('The page shows the real destination for lookalike, international and long return addresses', async t => {
  const f = fixture(t);
  for (const [redirect_uri, host] of [
    ['https://claude.ai.evil.example/api/mcp/auth_callback', 'claude.ai.evil.example'],
    ['https://xn--clude-vta.ai/%63laude.ai?next=claude.ai', 'xn--clude-vta.ai'],
    ['https://client.example:8443/' + 'claude.ai/'.repeat(40), 'client.example:8443'],
  ]) {
    const client_name = 'Claude\u202e\u0007 (claude.ai)';
    const { client_id } = await (await register(f, { client_name, redirect_uris: [redirect_uri] })).json();
    const page = await f.broker.fetch(f.callback(await f.start({ client_id, redirect_uri })));
    const html = await page.text();
    assert.ok(html.includes('<strong><bdi dir="ltr">' + host + '</bdi></strong>') && html.includes('>' + redirect_uri + '</code>'));
    assert.ok(html.includes('<bdi>Claude claude.ai</bdi>'));
    assert.ok(html.indexOf(redirect_uri) < html.indexOf('name="level"'));
    assert.match(html, /<strong>Someone sent you this link or you don’t recognize the return address\? Close this tab\.<\/strong>/);
  }
});
