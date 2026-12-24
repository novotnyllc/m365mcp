import assert from 'node:assert/strict';
import { digest, opaque } from '../src/clients.ts';
import { Broker } from '../src/oauth.ts';
import { client, provider } from './provider.mjs';
import { storage } from './storage.mjs';

export const issuer = 'https://resource.example';
export const resource = issuer + '/mcp';
export const tid = '11111111-1111-1111-1111-111111111111';
export const oid = '22222222-2222-2222-2222-222222222222';
export const other = '33333333-3333-3333-3333-333333333333';
export const apps = {
  read: '44444444-4444-4444-4444-444444444444',
  files: '55555555-5555-5555-5555-555555555555',
  send: '66666666-6666-6666-6666-666666666666',
};
const levelScopes = { read: ['Mail.Read'], files: ['Mail.Read', 'Files.Read'], send: ['Mail.Read', 'Files.Read', 'Mail.Send'] };
const verifier = opaque();
export const auth = {
  client_id: client, redirect_uri: 'http://127.0.0.1:28822/callback', response_type: 'code',
  resource, state: 'unique-state', code_challenge_method: 'S256', code_challenge: digest(verifier),
};
export const location = response => response.headers.get('Location');
export const cookie = response => response.headers.getSetCookie()[0].split(';')[0];
export const csrf = async response => (await response.clone().text()).match(/name="csrf" value="([^"]+)"/)[1];
export const post = (url, fields, headers) => new Request(url, {
  method: 'POST', body: new URLSearchParams(fields), headers,
});

export function fixture(t) {
  const db = storage();
  const upstream = provider(t, { tid, oid, clientId: Object.values(apps), name: '<signed>' });
  const env = {
    ISSUER: issuer, ENTRA_CLIENT_ID: apps.send, ENTRA_OIDC: upstream.assertion, ...upstream.pins,
    BROKER_KEYS: JSON.stringify({ active: 'a', keys: { a: opaque() } }),
  };
  const tenant = { invited: [oid, other], scopes: [...levelScopes.send] };
  const policy = { version: 'v1', tenants: { [tid]: tenant } };
  const levels = Object.entries(levelScopes).map(([id, scopes]) => ({ id, clientId: apps[id], scopes: [...scopes] }));
  const options = {
    audience: 'api://' + crypto.randomUUID(), name: 'Fixture', levels,
    resolve: chosen => chosen.length === 1 && Object.hasOwn(levelScopes, chosen[0]) ? { level: chosen[0], selected: chosen } : undefined,
    renderChoices: (options, { empty, details }) => details + (empty ? 'Nothing chosen' : '') + options.map(({ id }, i) =>
      `<input type="radio" name="choice" value="${id}"${i ? '' : ' checked'}>`).join(''),
    async handle(request, grant) {
      assert.ok(!request.headers.has('Authorization') && !request.headers.has('Cookie'));
      return Response.json({
        profile: grant.profileId, generation: grant.generation, lineage: grant.lineage, level: grant.level, selected: grant.selected, scopes: grant.scopes,
      });
    },
  };
  let broker;
  function start(params = {}) {
    const request = new Request(issuer + '/authorize?' + new URLSearchParams({ ...auth, ...params }));
    return broker.fetch(request);
  }
  async function consent(page, level = 'read', decision = 'allow', headers) {
    return broker.fetch(post(issuer + '/oauth/consent', [
      ['csrf', await csrf(page)], ['decision', decision], ...[level].flat().map(id => ['choice', id]),
    ], { Cookie: cookie(page), Origin: issuer, ...headers }));
  }
  function callback(page, claims = {}) {
    assert.equal(page.status, 303);
    return new Request(upstream.callback(location(page), claims), { headers: { Cookie: cookie(page) } });
  }
  async function choices(claims) {
    const login = await start();
    return broker.fetch(callback(login, claims));
  }
  async function select(level) {
    return consent(await choices(), level);
  }
  async function code(level) {
    const page = await select(level);
    const result = await broker.fetch(callback(page));
    assert.equal(result.status, 303);
    const url = new URL(location(result));
    assert.equal(url.origin + url.pathname, auth.redirect_uri);
    assert.equal(url.searchParams.get('state'), auth.state);
    assert.equal(url.searchParams.get('iss'), issuer);
    assert.ok(url.searchParams.get('code'));
    return url.searchParams.get('code');
  }
  function exchange(code, overrides = {}) {
    return broker.fetch(post(issuer + '/token', {
      grant_type: 'authorization_code', client_id: client, redirect_uri: auth.redirect_uri, resource, code,
      code_verifier: verifier, ...overrides,
    }));
  }
  async function connect(level) {
    const response = await exchange(await code(level));
    assert.equal(response.status, 200);
    return response.json();
  }
  function refresh(token, overrides = {}) {
    return broker.fetch(post(issuer + '/token', {
      grant_type: 'refresh_token', client_id: client, refresh_token: token, scope: 'mcp', resource, ...overrides,
    }));
  }
  function revoke(token, client_id = client) {
    return broker.fetch(post(issuer + '/revoke', { client_id, token }));
  }
  function call(token, extra = {}) {
    return broker.fetch(new Request(resource, {
      method: 'POST', headers: { Authorization: 'Bearer ' + token, Cookie: 'private', ...extra },
    }));
  }
  function restart() {
    broker = new Broker(db, { ...env, BROKER_POLICY: JSON.stringify(policy) }, options);
  }
  restart();
  return { db, env, upstream, tenant, policy, options, restart, levels, start, consent, callback,
    choices, select, code, exchange, connect, refresh, revoke, call, get broker() { return broker; } };
}
