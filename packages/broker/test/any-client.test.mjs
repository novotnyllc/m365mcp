import assert from 'node:assert/strict';
import test from 'node:test';
import { auth, fixture, issuer, location } from './flow.mjs';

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

async function lifecycle(f, client_id, redirect_uri, label) {
  const login = await f.start({ client_id, redirect_uri, prompt: 'consent' });
  assert.equal(login.status, 303);
  const page = await f.broker.fetch(f.callback(login));
  assert.ok((await page.clone().text()).includes('Continue only if you started this request in ' + label + '.'));
  const target = new URL(redirect_uri);
  const destination = target.origin === 'null' ? target.protocol : target.origin;
  assert.ok(page.headers.get('Content-Security-Policy').includes('https://login.microsoftonline.com ' + destination + ';'));
  const back = location(await f.broker.fetch(f.callback(await f.consent(page, ['Mail.Read']))));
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
      document.client_name + ' (' + new URL(document.client_id).host + ')');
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
  await lifecycle(f, client_id, redirect_uris[0], 'Cursor (cursor://anysphere.cursor-mcp)');
  await lifecycle(f, client_id, redirect_uris[2], 'Cursor (localhost)');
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
  assert.ok(html.includes('&lt;b&gt;Codex chatgpt.com&lt;/b&gt; (app.example)') && !html.includes('<b>Codex'));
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
  assert.match(await failure.text(), /We couldn’t verify this app[^]*unauthorized_client/);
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
  await lifecycle(f, await register1('http://localhost:3333'), 'http://localhost:3333', 'localhost');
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
  assert.equal((await f.consent(await f.choices(), ['Mail.Read'], 'allow', headers)).status, 400);
  await f.exchange('x', { grant_type: 'password' });
  assert.equal((await send('/token?x=1', { method: 'POST' })).status, 400);
  assert.deepEqual(counts(f), { callback_binding: 1, client_request: 3 });
});
