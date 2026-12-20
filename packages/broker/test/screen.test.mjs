import assert from 'node:assert/strict';
import { test } from 'node:test';
import { opaque } from '../src/clients.ts';
import { fixture, issuer, oid, post, resource, tid } from './flow.mjs';

const browser = { Accept: 'text/html,application/xhtml+xml,*/*;q=0.8' };
const name = 'Productivity Connector';

async function document(response, stage) {
  const html = await response.clone().text();
  assert.match(response.headers.get('Content-Type'), /^text\/html;/);
  assert.match(response.headers.get('Cache-Control'), /no-store/);
  assert.ok(html.includes('data-stage="' + stage + '"'));
  assert.ok(html.includes(name));
  assert.doesNotMatch(html, /Scope Ferry|<script[^>]* src=|<img |onclick=/);
  assert.doesNotMatch(html, /MS-SymbolLockup|Sign in with Microsoft/);
  const csp = response.headers.get('Content-Security-Policy');
  assert.match(csp, /default-src 'none'; frame-ancestors 'none'; base-uri 'none'; form-action 'self'/);
  assert.doesNotMatch(csp, /unsafe-|data:|\*/);
  const nonce = csp.match(/script-src 'nonce-([\w-]{43})'/)[1];
  assert.ok(csp.includes("style-src 'nonce-" + nonce + "'"));
  for (const tag of html.matchAll(/<(?:style|script)\b[^>]*>/g)) {
    assert.equal(tag[0].includes('nonce="' + nonce + '"'), true);
  }
  return html;
}
test('A missing organization or member name never exposes an ID as a display label', async t => {
  const f = fixture(t);
  for (const [language, member, organization] of [
    ['en', 'Signed-in member', 'Organization name unavailable'],
    ['es-ES', 'Miembro autenticado', 'Nombre de la organización no disponible'],
    ['ja', 'サインイン済みのメンバー', '組織名を取得できません'],
  ]) {
    const login = await f.start();
    const callback = f.callback(login, { name: oid });
    callback.headers.set('Accept-Language', language);
    const html = await (await f.broker.fetch(callback)).text();
    const visible = html.split('<details>')[0];
    assert.ok(visible.includes(member) && visible.includes(organization));
    assert.ok(!visible.includes(oid) && !visible.includes(tid));
    assert.ok(html.includes('(' + tid + ')') && html.includes('(' + oid + ')'));
  }
});

test('Browser errors and admin instructions stay separate from protocol errors and untrusted parameters', async t => {
  const f = fixture(t);
  f.options.name = name;
  const request = (path, headers = browser) => f.broker.fetch(new Request(issuer + path, { headers }));
  const failure = await request('/authorize?state=do-not-reflect');
  assert.equal(failure.status, 400);
  assert.doesNotMatch(await document(failure, 'error'), /do-not-reflect/);
  for (const Accept of ['*/*', 'application/json', 'text/html;q=0', 'application/json, text/html;q=0.2']) {
    assert.deepEqual(await (await request('/authorize', { Accept })).json(), { error: 'invalid_request' });
  }
  assert.equal((await request('/mcp')).status, 401);
  const token = await f.broker.fetch(post(issuer + '/token', { grant_type: 'invalid' }, browser));
  assert.equal((await token.json()).error, 'invalid_client');
  const state = 'admin.' + opaque();
  const admin = await request('/oauth/callback?' + new URLSearchParams({ admin_consent: 'True', state, tenant: tid }));
  const html = await document(admin, 'admin');
  assert.match(html, /cannot confirm consent/);
  assert.ok(!html.includes(state) && !html.includes(tid));
  assert.ok(!html.includes('<form') && !html.includes(resource));
});

test('One scope picker after Microsoft sign-in, no added scopes, client-bound cancel and disconnect', async t => {
  const f = fixture(t);
  f.tenant.label = 'Example & Co';
  f.options.name = name;
  f.options.subtitle = 'For <work>';
  f.options.choiceAssets = { css: '.example{}', js: 'void 0;' };
  f.restart();
  const page = await f.choices();
  const html = await document(page, 'choices');
  assert.match(html, /Example &amp; Co/);
  assert.match(html, /For &lt;work&gt;/);
  assert.match(html, /data-theme="system"/);
  assert.match(html, /value="allow">Connect/);
  assert.match(html, /openid, profile, offline_access/);
  assert.doesNotMatch(html, /checked>|value="disconnect"|name="right"|Review choices/);
  assert.equal((await f.consent(page, [], 'disconnect')).status, 400);
  const prior = await f.connect();
  const choices = await f.choices(prior.access_token);
  assert.match(await choices.clone().text(), /value="Mail.Read" checked/);
  assert.equal((await f.consent(choices, [], 'cancel')).status, 303);
  assert.equal((await f.call(prior.access_token)).status, 200);
  const again = await f.choices(prior.access_token);
  const receipt = await f.consent(again, [], 'disconnect', browser);
  const outcome = await document(receipt, 'outcome');
  assert.match(outcome, /Connection revoked/);
  assert.match(outcome, /error=access_denied/);
  assert.equal((await f.call(prior.access_token)).status, 401);
  assert.equal((await f.consent(again, [], 'disconnect')).status, 400);
});
