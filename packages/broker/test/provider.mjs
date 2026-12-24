import assert from 'node:assert/strict';
import { exportJWK, generateKeyPair, SignJWT } from 'jose';
import { digest, opaque } from '../src/clients.ts';

export const client = 'https://chatgpt.com/oauth/codex/client.json';
const login = 'https://login.microsoftonline.com';
const signing = await generateKeyPair('RS256');
const worker = await generateKeyPair('RS256');
const jwk = { ...await exportJWK(signing.publicKey), kid: 'synthetic' };
const seconds = () => Math.floor(Date.now() / 1000);

// Pass null instead of a node:test context when routing workerd outbound requests explicitly.
// Each application redeems only its own codes and refresh tokens, as in Entra.
export function provider(t, { tid, oid, clientId, name = 'Sample' }) {
  const apps = [clientId].flat();
  const codes = new Map();
  const refresh = new Map();
  const iss = 'https://oidc.cloudflare.com/accounts/' + crypto.randomUUID().replaceAll('-', '');
  const sub = 'worker:' + crypto.randomUUID();
  const fixture = {
    pins: { ENTRA_OIDC_ISSUER: iss, ENTRA_OIDC_SUBJECT: sub },
    assertion: {
      getToken() {
        const iat = seconds();
        return new SignJWT({
          iss, sub, execution: 'deployed', aud: 'api://AzureADTokenExchange', iat, nbf: iat, exp: iat + 300,
        }).setJti(crypto.randomUUID()).setProtectedHeader({ alg: 'RS256', kid: 'worker' }).sign(worker.privateKey);
      },
    },
    documents: { [client]: {
      client_id: client, client_name: 'Codex', redirect_uris: ['http://127.0.0.1/callback', 'http://localhost/callback'],
    } },
    fields: {},
    overrides: {},
    calls: [],
    status: 200,
    callback(location, claims = {}) {
      const url = new URL(location);
      assert.equal(url.origin, login);
      const params = url.searchParams;
      assert.ok(apps.includes(params.get('client_id')));
      assert.equal(params.get('code_challenge_method'), 'S256');
      const code = opaque();
      codes.set(code, { params, claims: { tid, oid, name, ...claims } });
      const callback = new URL(params.get('redirect_uri'));
      callback.search = new URLSearchParams({ state: params.get('state'), code }).toString();
      return callback.href;
    },
    async fetch(request) {
      const url = new URL(request.url);
      const document = fixture.documents[request.url];
      if (document) return document instanceof Function ? document() : Response.json(document);
      assert.equal(url.origin, login);
      if (url.pathname.endsWith('/discovery/v2.0/keys')) return Response.json({ keys: [jwk] });
      assert.ok(url.pathname.endsWith('/oauth2/v2.0/token'));
      const body = new URLSearchParams(await request.text());
      fixture.calls.push(body);
      assert.ok(apps.includes(body.get('client_id')));
      assert.ok(body.get('client_assertion'));
      const code = body.get('code');
      const entry = code ? codes.get(code) : refresh.get(body.get('refresh_token'));
      if (!entry || entry.params.get('client_id') !== body.get('client_id')) return Response.json({ error: 'invalid_grant' }, { status: 400 });
      const { params, claims } = entry;
      if (code) {
        codes.delete(code);
        assert.equal(body.get('redirect_uri'), params.get('redirect_uri'));
        assert.equal(digest(body.get('code_verifier')), params.get('code_challenge'));
      }
      await fixture.beforeToken?.(body);
      const id_token = await new SignJWT({
        iss: login + '/' + claims.tid + '/v2.0', aud: body.get('client_id'), acct: 0,
        sub: 'synthetic-' + claims.oid, iat: seconds(), exp: seconds() + 3600,
        nonce: params.get('nonce'), ...claims, ...fixture.overrides,
      }).setProtectedHeader({ alg: 'RS256', kid: jwk.kid }).sign(signing.privateKey);
      const fields = {
        id_token, token_type: 'Bearer', access_token: 'upstream-' + opaque(),
        refresh_token: 'renewal-' + opaque(), expires_in: 3600, scope: body.get('scope'),
        ...fixture.fields,
      };
      refresh.set(fields.refresh_token, entry);
      return Response.json(fields, { status: fixture.status });
    },
  };
  if (t) t.mock.method(globalThis, 'fetch', (url, init) => fixture.fetch(new Request(url, init)));
  return fixture;
}
