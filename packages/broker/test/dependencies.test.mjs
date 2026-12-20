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

function mixedRights() {
  const remove = { ...read('mail.remove'), effect: 'write' };
  const send = { ...read('mail.send', undefined, 'Send'), effect: 'send' };
  const target = read('mail.messages.targets');
  const unsubscribe = {
    ...read('mail.unsubscribe', [[target.id]], 'Send'), effect: 'send',
    requiresRights: ['mail.read', send.id, remove.id],
  };
  const recall = { ...read('mail.recall', [[target.id]]), effect: 'write', requiresRights: ['mail.read'] };
  return [unsubscribe, recall, send, remove, read('mail.read'), target];
}

test('Mixed actions require the exact action, all local permissions and a reachable read producer', async t => {
  const rights = mixedRights();
  const f = setup(t, rights);
  const selected = ids(rights).filter(id => id !== 'mail.recall');
  for (const absent of selected.slice(1)) {
    const incomplete = await f.review(selected.filter(id => id !== absent));
    const html = await incomplete.clone().text();
    assert.match(html, /data-stage="choices"/);
    assert.match(html, /role="alert">Some actions require additional permissions/);
    assert.ok(!html.includes('value="' + absent + '" checked'));
    assert.equal((await f.consent(incomplete, [], 'cancel')).status, 303);
  }
  assert.equal(f.db.sql.exec("SELECT count(*) AS n FROM broker_records WHERE kind IN ('family','code')").one().n, 0);
  const permissionsOnly = await f.connect(selected.slice(1));
  const active = async pair => (await (await f.call(pair.access_token)).json()).rights;
  assert.deepEqual(await active(permissionsOnly), selected.slice(1));
  const all = await f.connect(selected);
  assert.deepEqual(await active(all), selected);
  const recall = await f.connect(['mail.recall', 'mail.read', 'mail.messages.targets']);
  assert.deepEqual(await active(recall), ['mail.recall', 'mail.read', 'mail.messages.targets']);
  let dispatched = false;
  f.options.handle = async (_request, grant) => grant.dispatch('mail.unsubscribe', () => async () => {
    dispatched = true;
    return new Response('synthetic');
  });
  assert.equal((await f.call(permissionsOnly.access_token)).status, 400);
  assert.equal(dispatched, false);
  assert.equal((await f.call(all.access_token)).status, 200);
  assert.equal(dispatched, true);
});

test('Mixed dependency metadata is canonical, policy-limited and cannot reactivate withdrawn authority', async t => {
  const rights = mixedRights();
  const f = setup(t, rights);
  const before = await f.connect(ids(rights));
  const get = async pair => (await f.call(pair.access_token)).json();
  const current = await get(before);
  rights[0].requiresRights.reverse();
  f.restart();
  assert.deepEqual(await get(before), current);
  f.tenant.rights = ids(rights).filter(id => id !== 'mail.remove');
  f.restart();
  const restricted = await get(before);
  assert.equal(restricted.eligible['mail.remove'], undefined);
  assert.equal(restricted.eligible['mail.unsubscribe'], undefined);
  assert.deepEqual(restricted.rights, ['mail.recall', 'mail.send', 'mail.read', 'mail.messages.targets']);
  assert.equal((await f.review(['mail.unsubscribe'])).status, 400);
  f.tenant.rights = ids(rights);
  f.restart();
  assert.deepEqual((await get(before)).rights, restricted.rights);
  const fresh = await f.connect(ids(rights));
  rights[3].revision = 'updated-removal';
  f.restart();
  rights[3].revision = '1';
  f.restart();
  assert.deepEqual((await get(fresh)).rights, restricted.rights);
  const prior = await f.connect(ids(rights));
  rights[0].requiresRights = ['mail.read', 'mail.send'];
  f.restart();
  assert.ok(!(await get(prior)).rights.includes('mail.unsubscribe'));
});

test('Approval loss propagates through mixed prerequisite chains. Pure cycles and missing prerequisites stay hidden', async t => {
  const rights = mixedRights();
  const chain = { ...read('chain'), effect: 'write', requiresRights: ['mail.unsubscribe'] };
  const loop = { ...read('loop'), requiresRights: ['cycle'] };
  const cycle = { ...read('cycle'), requiresAny: [['loop']] };
  const missing = { ...read('missing'), requiresRights: ['unregistered'] };
  const f = setup(t, [chain, loop, cycle, missing, ...rights]);
  const pair = await f.connect([chain.id, ...ids(rights)]);
  const before = await (await f.call(pair.access_token)).json();
  assert.equal(before.eligible.chain, 'on');
  for (const id of [loop.id, cycle.id, missing.id]) {
    assert.equal(before.eligible[id], undefined);
    assert.equal((await f.review([id])).status, 400);
  }
  f.tenant.approved = ['ReadWrite'];
  f.restart();
  const limited = await (await f.call(pair.access_token)).json();
  assert.equal(limited.eligible.chain, 'admin-pending');
  assert.equal((await f.review(['chain'])).status, 400);
  assert.deepEqual(limited.rights, ['mail.recall', 'mail.remove', 'mail.read', 'mail.messages.targets']);
  f.tenant.approved.push('Send');
  f.restart();
  const restored = await (await f.call(pair.access_token)).json();
  assert.deepEqual(restored.rights, limited.rights);
  assert.equal(restored.eligible.chain, 'off');
});

test('Invalid mixed prerequisite declarations cannot authorize a catalog', t => {
  const f = fixture(t);
  for (const bad of [null, [], 'read', [''], ['bad id'], [3], [['read']], ['send'], ['read', 'read']]) {
    f.rights[2].requiresRights = bad;
    assert.throws(() => f.restart());
  }
  f.rights[2].requiresRights = ['read'];
  f.rights[2].requiresEligible = 'read';
  assert.throws(() => f.restart());
  delete f.rights[2].requiresEligible;
  f.rights[0].mode = 'program';
  assert.throws(() => f.restart());
});
