import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { test } from 'node:test';
import { opaque } from '../src/clients.ts';
import { auth, cookie, csrf, fixture, issuer, oid, post, resource, tid } from './flow.mjs';

const browser = { Accept: 'text/html,application/xhtml+xml,*/*;q=0.8' };
const name = 'Productivity Connector';

async function document(response, stage) {
  const html = await response.clone().text();
  assert.match(response.headers.get('Content-Type'), /^text\/html;/);
  assert.match(response.headers.get('Cache-Control'), /no-store/);
  assert.ok(html.includes('data-stage="' + stage + '"'));
  assert.ok(html.includes(name));
  assert.doesNotMatch(html, /Scope Ferry|<script[^>]* src=|<img |onclick=/);
  if (stage !== 'start') assert.doesNotMatch(html, /MS-SymbolLockup|Sign in with Microsoft/);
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

test('Only sign-in uses the official Microsoft symbol and starts account selection', async t => {
  const f = fixture(t);
  f.options.name = name;
  const pair = await f.connect();
  f.options.handle = async (_request, grant) => new Response(grant.approvalLink('request'));
  f.options.approval = {
    async preview() { return '<h2>Review the change</h2>'; },
    async confirm() { return new Response('Completed.'); },
  };
  const approve = await (await f.call(pair.access_token)).text();
  const authorize = issuer + '/authorize?' + new URLSearchParams(auth);
  const localized = (url, language) => f.broker.fetch(new Request(url, { headers: { 'Accept-Language': language } }));
  for (const [start, label] of [
    [await f.start(), 'Sign in with Microsoft'],
    [await f.start({}, pair.access_token), 'Sign in with Microsoft'],
    [await localized(authorize, 'es-MX'), 'Iniciar sesión con Microsoft'],
    [await localized(approve, 'ja'), 'Microsoft でサインイン'],
  ]) {
    const html = await document(start, 'start');
    const button = html.match(/<button name="decision" value="allow"[^>]*>(.*?)<\/button>/s)[1];
    assert.ok(button.includes(label));
    const symbol = button.match(/<span aria-hidden="true">(<svg .*?<\/svg>)<\/span>/s)[1];
    assert.equal(createHash('sha256').update(symbol).digest('hex'),
      '929f48f88c8ca7f3f5d294be47ec4caf51acc28ac25340c19a903125d7ecd84a');
    assert.equal(html.split('MS-SymbolLockup').length, 2);
    const response = await f.consent(start);
    assert.equal(response.status, 303);
    const url = new URL(response.headers.get('Location'));
    assert.equal(url.origin + url.pathname, 'https://login.microsoftonline.com/organizations/oauth2/v2.0/authorize');
    assert.equal(url.searchParams.get('prompt'), 'select_account');
    assert.equal(url.searchParams.get('scope'), 'openid profile');
  }
});

test('Choice assets are nonce-locked and limited to the picker. Technical fields and labels are escaped', async t => {
  const f = fixture(t);
  f.options.name = name;
  f.options.startSummary = 'Connect your Microsoft 365 work account.';
  f.options.choiceAssets = { css: '.option-demo{padding:0}', js: 'document.body.dataset.demo="ready"' };
  f.options.renderChoices = () => '<p class="option-demo">Custom picker</p>';
  f.tenant.label = 'Example & <Organization>';
  f.restart();
  const start = await f.start();
  const page = await document(start, 'start');
  assert.ok(page.includes(f.options.startSummary));
  assert.ok(page.includes(auth.redirect_uri) && page.includes(auth.client_id));
  assert.ok(!page.includes(auth.state) && !page.includes(auth.code_challenge));
  assert.doesNotMatch(page, /option-demo|dataset.demo/);
  const choices = await f.choices(undefined, { name: '<Member>', email: 'example@example.org' });
  const picker = await document(choices, 'choices');
  assert.match(picker, /option-demo\{padding:0\}/);
  assert.match(picker, /dataset.demo/);
  assert.match(picker, /&lt;Member&gt;/);
  assert.match(picker, /example@example.org/);
  assert.match(picker, /Example &amp; &lt;Organization&gt;/);
  assert.ok(!picker.includes(oid));
  assert.ok(picker.includes('(' + tid + ')'));
  assert.ok(!picker.split('<details>')[0].includes(tid));
  const review = await f.consent(choices, ['read']);
  const html = await document(review, 'review');
  assert.doesNotMatch(html, /option-demo|dataset.demo/);
  assert.notEqual(choices.headers.get('Content-Security-Policy'), review.headers.get('Content-Security-Policy'));
  f.options.choiceAssets = { js: '</script><script>unexpected()', css: '' };
  assert.equal((await f.choices()).status, 400);
});

test('A missing organization or member name never exposes an ID as a display label', async t => {
  const f = fixture(t);
  for (const [language, member, organization] of [
    ['en', 'Signed-in member', 'Organization name unavailable'],
    ['es-ES', 'Miembro autenticado', 'Nombre de la organización no disponible'],
    ['ja', 'サインイン済みのメンバー', '組織名を取得できません'],
  ]) {
    const login = await f.consent(await f.start());
    const callback = f.callback(login, { name: oid });
    callback.headers.set('Accept-Language', language);
    const html = await (await f.broker.fetch(callback)).text();
    const visible = html.split('<details>')[0];
    assert.ok(visible.includes(member) && visible.includes(organization));
    assert.ok(!visible.includes(oid) && !visible.includes(tid));
    assert.ok(html.includes('(' + tid + ')') && html.includes('(' + oid + ')'));
  }
});

test('Edit choices restores only the reviewed draft and consumes the old form without changing the grant', async t => {
  const f = fixture(t);
  const pair = await f.connect(['read', 'file']);
  const old = await (await f.call(pair.access_token)).json();
  const review = await f.review(['read', 'send'], pair.access_token);
  const partial = await review.clone().text();
  assert.match(partial, /Remove immediately.*Add when the connection completes.*Keep selection/s);
  assert.match(partial, /even if you cancel at Microsoft or the connection fails/);
  assert.match(partial, /Remove and continue/);
  assert.doesNotMatch(partial, /will stop working immediately/);
  const other = await f.review(['send'], pair.access_token);
  assert.match(await other.text(), /will stop working immediately/);
  const revoke = await (await f.review([], pair.access_token)).text();
  assert.match(revoke, /Revoke this connection\?/);
  assert.match(revoke, /Other connections and Microsoft consent stay in place/);
  assert.match(revoke, /class="destructive">Revoke access/);
  const edit = await f.consent(review, [], 'edit');
  const html = await edit.clone().text();
  assert.match(html, /value="read" checked/);
  assert.match(html, /value="send" checked/);
  assert.doesNotMatch(html, /value="file" checked/);
  assert.notEqual(await csrf(edit), await csrf(review));
  assert.notEqual(cookie(review), cookie(edit));
  assert.equal((await f.consent(review)).status, 400);
  assert.equal((await f.consent(edit, [], 'cancel')).status, 303);
  assert.deepEqual(await (await f.call(pair.access_token)).json(), old);
  const empty = await f.review([]);
  const none = await empty.clone().text();
  assert.match(none, /No access selected/);
  assert.doesNotMatch(none, /<button name="decision" value="allow"/);
  const changed = await f.consent(empty, [], 'edit');
  assert.equal(changed.status, 200);
  const next = await f.consent(changed, ['read']);
  assert.equal((await f.consent(next, ['file'], 'edit')).status, 400);
  assert.equal((await f.consent(await f.start(), [], 'edit')).status, 400);
});

test('Browser errors and admin instructions stay separate from protocol errors and untrusted parameters', async t => {
  const f = fixture(t);
  f.options.name = name;
  const request = (path, headers = browser) => f.broker.fetch(new Request(issuer + path, { headers }));
  const failure = await request('/authorize?state=do-not-reflect');
  assert.equal(failure.status, 400);
  assert.doesNotMatch(await document(failure, 'error'), /do-not-reflect/);
  for (const Accept of ['*/*', 'application/json', 'text/html;q=0', 'application/json, text/html;q=0.2']) {
    assert.deepEqual(await (await request('/approve', { Accept })).json(), { error: 'invalid_request' });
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

test('Only a browser receives HTML cancellation and escaped approval outcomes', async t => {
  const f = fixture(t);
  f.options.name = name;
  const pair = await f.connect();
  f.options.handle = async (_request, grant) => new Response(grant.approvalLink('request'));
  f.options.approval = {
    acceptedSummary: 'Delivery is <unconfirmed>.',
    async preview() { return '<h2>Review the change</h2>'; },
    async confirm() { return new Response('Unknown. <private>'); },
  };
  async function visit() {
    const first = await f.broker.fetch(new Request(await (await f.call(pair.access_token)).text()));
    const login = await f.consent(first);
    return f.broker.fetch(f.callback(login));
  }
  const confirm = await visit();
  assert.match(await document(confirm, 'confirm'), /Approve change/);
  const outcome = await document(await f.consent(confirm, [], 'allow', browser), 'outcome');
  assert.match(outcome, /Unknown\. &lt;private&gt;/);
  assert.match(await document(await f.consent(await visit(), [], 'cancel', browser), 'outcome'), /Review canceled/);
  assert.match(outcome, /Check the receipt in Codex/);
  assert.doesNotMatch(outcome, /Delivery is/);
  assert.equal(await (await f.consent(await visit())).text(), 'Unknown. <private>');
  f.options.approval.confirm = async () => new Response('Accepted. ');
  assert.equal(await (await f.consent(await visit())).text(), 'Accepted. ');
  const accepted = await document(await f.consent(await visit(), [], 'allow', browser), 'outcome');
  assert.match(accepted, /Accepted\..*Delivery is &lt;unconfirmed&gt;\./s);
});

test('A dependent choice can remain dormant only while its prerequisite is eligible', async t => {
  const f = fixture(t);
  f.rights[2].requiresEligible = 'read';
  f.tenant.rights = ['send'];
  f.restart();
  const hidden = await f.choices();
  assert.doesNotMatch(await hidden.clone().text(), /<input[^>]*name="right"|<button[^>]*value="allow"/);
  assert.equal((await f.consent(hidden, ['send'])).status, 400);
  f.tenant.rights.push('read');
  f.tenant.approved = ['Send'];
  f.restart();
  const pending = await f.choices();
  assert.doesNotMatch(await pending.clone().text(), /<input[^>]*value="send"/);
  assert.equal((await f.consent(pending, ['send'])).status, 400);
  f.tenant.approved.push('ReadWrite');
  f.restart();
  const prior = await f.connect(['send']);
  const before = await (await f.call(prior.access_token)).json();
  assert.deepEqual(before.rights, ['send']);
  assert.equal(before.eligible.read, 'off');
  f.tenant.rights = ['send'];
  f.restart();
  assert.equal((await f.call(prior.access_token)).status, 401);
});

test('Localized review uses trusted prior and selection and escapes app-provided text', async t => {
  const f = fixture(t);
  f.options.name = name;
  const pair = await f.connect(['read', 'file']);
  f.options.describeChoice = (right, language) => ({
    label: '<' + right.id + '>', description: 'Acción ' + language,
  });
  f.options.review = (selected, prior, language) => {
    assert.equal(language, 'es-MX');
    assert.deepEqual(selected.map(right => right.id), ['read', 'send']);
    assert.deepEqual(prior.map(right => right.id), ['read', 'file']);
    return { disclosure: 'Perfil <incluido>', changes: ['Cambio & aviso <1>'] };
  };
  const next = await f.consent(await f.choices(pair.access_token), ['send', 'read'], 'allow',
    { ...browser, 'Accept-Language': 'es-MX' });
  const review = await document(next, 'review');
  assert.match(review, /<html lang="es"/);
  assert.match(review, /Quitar de inmediato.*&lt;file&gt;.*Añadir al completar.*&lt;send&gt;.*Conservar selección.*&lt;read&gt;/s);
  assert.match(review, /Acción es-MX.*Perfil &lt;incluido&gt;.*Cambio &amp; aviso &lt;1&gt;.*Quitar y continuar/s);
  assert.match(review, /¿No reconoces la cuenta\?/);
  assert.doesNotMatch(review, /Remove immediately|Keep selection|Cancel<|Edit choices|Approval|<incluido>/);
});

test('An authenticated change uses a localized action verb and accessible escaped consequence', async t => {
  const f = fixture(t);
  f.options.name = name;
  const pair = await f.connect();
  f.options.handle = async (_request, grant) => new Response(grant.approvalLink('change'));
  f.options.approval = {
    async preview(ref, _grant, lang) {
      assert.equal(ref, 'change');
      assert.equal(lang, 'ja-JP');
      return { html: '<h2>変更内容</h2>', submitLabel: '今すぐ<送信>', consequence: '宛先 <例> に送信します。' };
    },
    async confirm(_ref, _grant, _ack, lang) {
      assert.equal(lang, 'ja-JP');
      return new Response('Accepted. ');
    },
    acceptedSummary: language => language === 'ja-JP' ? '配信は未確認です。' : 'Delivery is unconfirmed.',
  };
  const first = await f.broker.fetch(new Request(await (await f.call(pair.access_token)).text()));
  const callback = f.callback(await f.consent(first));
  callback.headers.set('Accept-Language', 'ja-JP');
  const confirm = await f.broker.fetch(callback);
  const html = await document(confirm, 'confirm');
  assert.match(html, /<html lang="ja"/);
  assert.match(html, /id="consequence"><strong>宛先 &lt;例&gt; に送信します。/);
  assert.match(html, /aria-describedby="consequence">今すぐ&lt;送信&gt;/);
  assert.match(html, /キャンセル/);
  const result = await f.consent(confirm, [], 'allow', { ...browser, 'Accept-Language': 'ja-JP' });
  assert.match(await document(result, 'outcome'), /受付済み.*配信は未確認です。/s);
});

test('A browser receives a receipt only for committed removals with the bound OAuth return', async t => {
  const f = fixture(t);
  f.options.name = name;
  for (const selected of [[], ['read', 'send'], ['send']]) {
    const pair = await f.connect(['read', 'file']);
    const before = await f.review(selected, pair.access_token);
    const canceled = await f.consent(before, [], 'cancel', browser);
    assert.equal(canceled.status, 303);
    const review = await f.review(selected, pair.access_token);
    const response = await f.consent(review, [], 'allow', browser);
    assert.equal((await f.consent(review)).status, 400);
    let receipt = response;
    if (selected.length) {
      const auth = new URL(response.headers.get('Location'));
      const error = new URLSearchParams({ state: auth.searchParams.get('state'), error: 'access_denied', error_description: 'secret-provider-detail' });
      const callback = new Request(issuer + '/oauth/callback?' + error, { headers: { ...browser, Cookie: cookie(response) } });
      receipt = await f.broker.fetch(callback);
      assert.equal((await f.broker.fetch(callback)).status, 400);
    }
    const html = await document(receipt, 'outcome');
    assert.match(html, selected.includes('read') ? /Access reduced/ : /Connection revoked/);
    if (selected.length) assert.match(html, /No new access was added/);
    assert.match(html, /Access removed.*<strong>file<\/strong>/s);
    assert.doesNotMatch(html, /secret-provider-detail|<form|<strong>send<\/strong>/);
    const link = html.match(/<a class="return" href="([^"]+)" rel="noreferrer noopener" referrerpolicy="no-referrer">Return to Codex<\/a>/)[1];
    const url = new URL(link.replaceAll('&amp;', '&'));
    assert.equal(url.origin + url.pathname, auth.redirect_uri);
    assert.deepEqual([...url.searchParams], [['state', auth.state], ['iss', issuer], ['error', 'access_denied']]);
    const after = await f.call(pair.access_token);
    if (selected.includes('read')) assert.deepEqual((await after.json()).rights, ['read']);
    else assert.equal(after.status, 401);
  }
});

test('Only configured products get escaped subtitles and recovery describes conditional removals', async t => {
  const f = fixture(t);
  f.options.name = name;
  assert.doesNotMatch(await document(await f.start(), 'start'), /<header[^>]*>.*?<small>/s);
  f.options.subtitle = 'For <example> & others';
  for (const response of [await f.start(), await f.choices(), await f.review(['read'])]) {
    const header = (await response.text()).split('</header>')[0];
    assert.match(header, /<small>For &lt;example&gt; &amp; others<\/small>/);
  }
  f.options.subtitle = language => language?.startsWith('ja') ? 'Microsoft 365 向け' :
    language?.startsWith('es') ? 'Para Microsoft 365' : 'For Microsoft 365';
  for (const [language, description, reminder] of [
    ['en-US', 'For Microsoft 365', 'If you confirmed any removals'],
    ['es-MX', 'Para Microsoft 365', 'Si confirmaste la eliminación'],
    ['ja-JP', 'Microsoft 365 向け', 'アクセス権の削除を確定した場合'],
  ]) {
    const headers = { ...browser, 'Accept-Language': language };
    const response = await f.broker.fetch(new Request(issuer + '/oauth/callback?state=unverified', { headers }));
    assert.equal(response.status, 400);
    const page = await document(response, 'error');
    assert.ok(page.includes('<small>' + description + '</small>') && page.includes(reminder));
    assert.doesNotMatch(page, /unverified|Connection revoked|Access reduced|<a class="return"/);
  }
});
