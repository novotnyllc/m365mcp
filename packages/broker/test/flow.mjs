import assert from 'node:assert/strict';
import { client, digest, opaque } from '../src/clients.ts';
import { Broker } from '../src/oauth.ts';
import { provider } from './provider.mjs';
import { storage } from './storage.mjs';

export const issuer = 'https://resource.example';
export const resource = issuer + '/mcp';
export const tid = '11111111-1111-1111-1111-111111111111';
export const oid = '22222222-2222-2222-2222-222222222222';
export const other = '33333333-3333-3333-3333-333333333333';
const clientId = '44444444-4444-4444-4444-444444444444';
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
  const upstream = provider(t, { tid, oid, clientId, name: '<signed>' });
  const env = {
    ISSUER: issuer, ENTRA_CLIENT_ID: clientId, ENTRA_OIDC: upstream.assertion, ...upstream.pins,
    BROKER_KEYS: JSON.stringify({ active: 'a', keys: { a: opaque() } }),
  };
  const tenant = {
    invited: [oid, other], rights: ['read', 'file', 'send', 'pending'],
    approved: ['ReadWrite', 'Send'], reviewed: ['ReadWrite', 'Send', 'Calendar'],
  };
  const policy = { version: 'v1', tenants: { [tid]: tenant } };
  const rights = ['read', 'file', 'send', 'pending', 'forbidden'].map((id, index) => ({
    id, revision: 'r1', label: id, description: 'Enable ' + id, effect: index === 0 ? 'read' : 'write',
    scopes: [index === 2 ? 'Send' : index === 3 ? 'Calendar' : 'ReadWrite'], limits: { target: 'sample' },
  }));
  const options = {
    audience: 'api://' + crypto.randomUUID(), name: 'Fixture', rights,
    async handle(request, grant) {
      assert.ok(!request.headers.has('Authorization') && !request.headers.has('Cookie'));
      return Response.json({
        profile: grant.profileId, rev: grant.rev, revision: grant.revision, generation: grant.generation,
        lineage: grant.lineage, rights: grant.rights.map(right => right.id),
        eligible: Object.fromEntries(grant.eligible.map(r => [r.id, r.status])),
      });
    },
  };
  let broker;
  function start(params = {}, prior) {
    const request = new Request(issuer + '/authorize?' + new URLSearchParams({ ...auth, ...params }));
    return prior ? broker.authorizeReplacement(request, prior) : broker.fetch(request);
  }
  async function consent(page, selected = [], decision = 'allow', headers) {
    return broker.fetch(post(issuer + '/oauth/consent', [
      ['csrf', await csrf(page)], ['decision', decision], ...selected.map(id => ['right', id]),
    ], { Cookie: cookie(page), Origin: issuer, ...headers }));
  }
  function callback(page, claims = {}) {
    assert.equal(page.status, 303);
    return new Request(upstream.callback(location(page), claims), { headers: { Cookie: cookie(page) } });
  }
  async function choices(prior, claims) {
    const login = await consent(await start({}, prior));
    return broker.fetch(callback(login, claims));
  }
  async function review(selected, prior) {
    return consent(await choices(prior), selected);
  }
  async function code(selected = ['read'], prior) {
    const page = await consent(await review(selected, prior));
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
  async function connect(selected, prior) {
    const response = await exchange(await code(selected, prior));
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
  return { db, env, upstream, tenant, policy, options, restart, rights, start, consent, callback,
    choices, review, code, exchange, connect, refresh, revoke, call, get broker() { return broker; } };
}
