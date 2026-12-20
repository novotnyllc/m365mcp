import assert from 'node:assert/strict';
import { test } from 'node:test';
import { reachable } from '../src/grants.ts';
import { cookie, csrf, fixture, issuer, location } from './flow.mjs';

const read = (id, requiresAny, scope = 'ReadWrite') => ({
  id, label: id, description: 'View ' + id, effect: 'read', revision: '1', scopes: [scope], requiresAny,
});
const ids = rights => rights.map(right => right.id);

function setup(t, rights) {
  const f = fixture(t);
  f.options.rights = rights;
  f.tenant.rights = ids(rights);
  f.restart();
  return f;
}

test('Dependent read closure requires one reachable producer in every group, regardless of order', () => {
  const rights = [
    read('child', [['child', 'parent']]), read('parent', [['child', 'base'], ['other', 'next']]),
    read('other', [['orphan']]), read('orphan', [['other']]), read('alone', [['alone']]), read('base'), read('next'),
  ];
  assert.deepEqual(ids(reachable(rights, 'eligible')), ['child', 'parent', 'base', 'next']);
  assert.deepEqual(ids(reachable([...rights].reverse(), 'selected')), ['next', 'base', 'parent', 'child']);
  assert.deepEqual(ids(reachable(rights.slice(0, -1), 'selected')), ['base']);
  const program = { ...read('program'), mode: 'program', requiresEligible: 'base' };
  assert.deepEqual(reachable([program], 'eligible'), []);
  assert.deepEqual(reachable([program], 'selected'), [program]);
});

test('Malformed producer groups, unknown roles and program-mode producers fail closed', t => {
  const f = fixture(t);
  for (const bad of [null, 'read', [], [null], ['read'], [[]], [['']], [[' bad']], [[3]], [['read', 'read']], [['file']]]) {
    f.rights[2].requiresAny = bad;
    assert.throws(() => f.restart());
  }
  f.rights[2].requiresAny = [['read']];
  f.rights[0].mode = 'program';
  assert.throws(() => f.restart());
  delete f.rights[0].mode;
  f.rights[2].requiresEligible = 'read';
  assert.throws(() => f.restart());
});

test('Missing or disallowed producers are hidden and unselectable. Pending scopes do not authorize', async t => {
  const f = setup(t, [read('base'), read('blocked'), read('dependent', [['blocked', 'base', 'missing']]),
    read('unavailable', [['blocked', 'missing']]), read('pending', undefined, 'Calendar'), read('needsAdmin', [['pending']])]);
  f.tenant.rights = f.tenant.rights.filter(id => id !== 'blocked');
  f.options.handle = async (_req, grant) => Response.json({ eligible: grant.eligible, rights: grant.rights });
  f.restart();
  const picker = await f.choices();
  const page = await picker.clone().text();
  assert.doesNotMatch(page, /value="(?:blocked|missing|unavailable|needsAdmin|pending)"/);
  assert.match(page, /View needsAdmin/);
  for (const id of ['blocked', 'missing', 'unavailable', 'pending', 'needsAdmin']) {
    assert.equal((await f.review([id])).status, 400);
  }
  const pair = await f.connect(['dependent', 'base']);
  const grant = await (await f.call(pair.access_token)).json();
  assert.doesNotMatch(JSON.stringify(grant), /blocked|missing|unavailable/);
  assert.equal(grant.eligible.find(item => item.id === 'needsAdmin').status, 'admin-pending');
  assert.deepEqual(ids(grant.rights), ['base', 'dependent']);
});

test('A valid but incomplete draft is editable without granting, silently selecting, or replaying', async t => {
  const f = setup(t, [read('root'), read('dependent', [['root']])]);
  const start = await f.choices();
  const incomplete = await f.consent(start, ['dependent'], 'allow', { 'Accept-Language': 'es-ES' });
  const page = await incomplete.clone().text();
  assert.match(page, /data-stage="choices"/);
  assert.match(page, /role="alert">Algunas acciones/);
  assert.match(page, /value="dependent" checked/);
  assert.doesNotMatch(page, /value="root" checked/);
  assert.notEqual(await csrf(start), await csrf(incomplete));
  assert.equal((await f.consent(start, ['root'])).status, 400);
  assert.equal(f.db.sql.exec("SELECT * FROM broker_records WHERE kind IN ('code','family')").length, 0);
  assert.match(await (await f.consent(incomplete, ['root', 'dependent'])).text(), /data-stage="review"/);
  assert.equal((await f.review(['root', 'root', 'dependent'])).status, 400);
});

test('Equivalent snapshots retain choices. Producer policy, scope or contract loss permanently drops descendants', async t => {
  const rule = [['root', 'other'], ['keep']];
  const rights = [read('root'), read('other'), read('middle', rule, 'Send'), read('last', [['middle']], 'Send'),
    read('keep', undefined, 'Send')];
  const f = setup(t, rights);
  const grant = await f.connect(['keep', 'middle', 'last', 'root']);
  const current = async token => (await (await f.call(token)).json()).rights;
  const prior = await current(grant.access_token);
  assert.deepEqual(prior, ['root', 'middle', 'last', 'keep']);
  rule.reverse();
  rule[1].reverse();
  f.restart();
  assert.deepEqual(await current(grant.access_token), prior);
  f.tenant.rights = ids(rights).filter(id => id !== 'root');
  f.restart();
  f.tenant.rights = ids(rights);
  f.restart();
  assert.deepEqual(await current(grant.access_token), ['keep']);
  const second = await f.connect(prior);
  f.tenant.approved = ['Send'];
  f.restart();
  f.tenant.approved.push('ReadWrite');
  f.restart();
  assert.deepEqual(await current(second.access_token), ['keep']);
  const third = await f.connect(prior);
  rights[0].revision = '2';
  f.restart();
  rights[0].revision = '1';
  f.restart();
  assert.deepEqual(await current(third.access_token), ['keep']);
});

test('Switching read producers immediately removes dependent access until the replacement completes', async t => {
  const f = setup(t, [read('one'), read('two'), read('consumer', [['one', 'two']]), read('keep')]);
  for (const keep of [[], ['keep']]) {
    const prior = await f.connect(['one', 'consumer', ...keep]);
    const review = await f.review(['two', 'consumer', ...keep], prior.access_token);
    const page = await review.clone().text();
    assert.match(page, /Remove immediately.*View consumer.*Add when the connection completes.*View consumer/s);
    const login = await f.consent(review);
    const before = await f.call(prior.access_token);
    if (keep.length) assert.deepEqual((await before.json()).rights, keep);
    else assert.equal(before.status, 401);
    const params = new URLSearchParams({ state: new URL(location(login)).searchParams.get('state'), error: 'access_denied' });
    const receipt = await f.broker.fetch(new Request(issuer + '/oauth/callback?' + params,
      { headers: { Cookie: cookie(login), Accept: 'text/html' } }));
    assert.match(await receipt.text(), /Access removed.*View consumer/s);
    f.restart();
    const after = await f.call(prior.access_token);
    if (keep.length) assert.deepEqual((await after.json()).rights, keep);
    else assert.equal(after.status, 401);
  }
});
