import assert from 'node:assert/strict';
import { test } from 'node:test';
import { fixture, issuer, resource } from './flow.mjs';

const marker = { path: '/fixture/message/one' };

function setup(t) {
  const f = fixture(t);
  const opened = [];
  f.options.handle = async (request, grant) => Response.json(grant.link(marker) ?? null);
  f.options.download = async (target, grant) => {
    grant.recheck();
    opened.push(target);
    if (f.fail) throw Error('private');
    return new Response('<script>file</script>').body;
  };
  f.restart();
  const link = async token => (await f.broker.fetch(new Request(resource, {
    method: 'POST', headers: { Authorization: 'Bearer ' + token } }))).json();
  const open = (url, method = 'GET') => f.broker.fetch(new Request(url, { method }));
  const records = () => f.db.sql.exec("SELECT * FROM broker_records WHERE kind='download'");
  return { ...f, f, opened, link, open, records };
}

test('a link works once, downloads without rendering and stores no readable request', async t => {
  const { f, link, open, opened, records } = setup(t);
  const { access_token } = await f.connect();
  const { url, expires } = await link(access_token);
  assert.match(url, new RegExp('^' + issuer + '/download/[\\w-]{43}$'));
  assert.ok(expires <= Date.now() + 300_000);
  assert.doesNotMatch(JSON.stringify(records()), new RegExp('/message/|' + url.split('/').at(-1)));
  f.restart();
  for (const method of ['HEAD', 'POST']) assert.equal((await open(url, method)).status, 405);
  assert.equal((await open(url + '?x=1')).status, 400);
  const results = await Promise.all([open(url), open(url)]);
  assert.deepEqual(results.map(r => r.status).sort(), [200, 404]);
  const file = results.find(r => r.ok);
  assert.equal(await file.text(), '<script>file</script>');
  assert.equal(file.headers.get('Content-Type'), 'application/octet-stream');
  assert.match(file.headers.get('Content-Disposition'), /^attachment/);
  assert.equal(file.headers.get('X-Content-Type-Options'), 'nosniff');
  assert.equal(file.headers.get('Access-Control-Allow-Origin'), '*');
  assert.match(file.headers.get('Cache-Control'), /no-store/);
  assert.equal((await open(url)).status, 404);
  assert.deepEqual(opened, [marker]);
  assert.doesNotMatch(JSON.stringify(f.db.sql.exec('SELECT * FROM broker_attempts')), /download/);
});

test('a link ends with its time, access token, connection and invitation', async t => {
  let now = Date.now();
  t.mock.method(Date, 'now', () => now);
  const { f, link, open, opened, records } = setup(t);
  const ends = async (change, reconnect = true) => {
    const tokens = await f.connect();
    const { url } = await link(tokens.access_token);
    await change(tokens);
    assert.equal((await open(url)).status, 404);
    if (reconnect) assert.equal((await f.call(tokens.access_token)).status, 401);
  };
  await ends(() => { now += 300_000; }, false);
  await ends(tokens => f.revoke(tokens.refresh_token));
  assert.ok(records().every(row => row.expires <= now));
  const late = await f.connect();
  now += 899_000;
  assert.ok((await link(late.access_token)).expires <= now + 1000);
  await ends(() => { f.tenant.invited = []; f.restart(); });
  assert.deepEqual(opened, []);
});

test('a failed download uses up its link without details', async t => {
  const { f, link, open } = setup(t);
  const { url } = await link((await f.connect()).access_token);
  f.fail = true;
  const failed = await open(url);
  assert.equal(failed.status, 502);
  assert.deepEqual(await failed.json(), { error: 'download_failed' });
  assert.equal((await open(url)).status, 404);
});

test('unused links are limited per person and never block a sign-in', async t => {
  const { f, link } = setup(t);
  const first = await f.connect();
  for (let i = 0; i < 64; i++) assert.ok(await link(first.access_token));
  assert.equal(await link(first.access_token), null);
  assert.equal(await link((await f.connect()).access_token), null);
  f.db.sql.exec("UPDATE broker_records SET subject='other' WHERE kind='download'");
  assert.ok(await link(first.access_token));
  f.db.sql.exec(`WITH RECURSIVE n(i) AS (SELECT 1 UNION ALL SELECT i+1 FROM n WHERE i<300)
    INSERT INTO broker_records SELECT 'extra'||i, 'download', 'x', 1, 'x', expires, kid, body FROM n, (SELECT * FROM broker_records WHERE kind='download' LIMIT 1)`.trim());
  assert.equal((await f.start()).status, 303);
});
