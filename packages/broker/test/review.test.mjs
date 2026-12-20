import assert from 'node:assert/strict';
import test from 'node:test';
import { fixture } from './flow.mjs';

function catalog(t) {
  const f = fixture(t);
  const read = f.rights[0];
  f.rights.push(
    { ...read, id: 'doc', label: 'Read <document>', description: 'Contents', separate: true },
    { ...read, id: 'script', mode: 'program', label: 'Run JavaScript', description: 'On documents',
      requiresAny: [['read', 'doc', 'hidden']] },
    { ...read, id: 'mail', mode: 'program', label: 'Mail program', requiresEligible: 'read' },
  );
  f.tenant.rights.push('doc', 'script', 'mail');
  f.options.groupChoice = ({ id, separate }, language) => ({
    service: id === 'mail' ? 'Mail' : language === 'es' ? 'Archivos' : 'Files & <folders>',
    icon: '<svg onload="bad()"><path d="M4 4h7"/><script>bad()</script></svg>', separate,
  });
  f.restart();
  return f;
}

const section = (html, key) => html.split('data-review="' + key + '">')[1].split('</section>')[0];

test('Service review groups by impact and escapes names, descriptions and read mappings', async t => {
  const f = catalog(t);
  const selected = ['read', 'send', 'script', 'doc'];
  const response = await f.review(selected);
  const html = section(await response.clone().text(), 'selected');
  assert.match(html, /Selected access \(4\).*Files &amp; &lt;folders&gt; \(4\)/);
  assert.match(html, /<h4>Changes and sending \(1\).*<h4>JavaScript \(1\).*<h4>Individual reads \(1\).*<h4>Read access \(1\)/);
  assert.match(html, /JavaScript can use<\/b><ul><li>read<\/li><li>Read &lt;document&gt;<\/li>/);
  assert.match(html, /<path d="M4 4h7"/);
  assert.doesNotMatch(html, /bad\(\)|onload|<document>|pending|>hidden<|forbidden|<details/);
  const edit = await f.consent(response, [], 'edit');
  for (const id of selected) assert.ok((await edit.clone().text()).includes('value="' + id + '" checked'));
  const pair = await f.connect(selected);
  const unchanged = section(await (await f.review(selected, pair.access_token)).text(), 'keep');
  assert.match(unchanged, /Keep selection \(4\).*Unchanged.*<details class="service-group"><summary>.*Files.*Changes and sending \(1\) · JavaScript \(1\) · Individual reads \(1\) · Read access \(1\)<\/span><\/summary>/);
  assert.match(unchanged, /JavaScript can use.*Read &lt;document&gt;/);
  assert.equal(unchanged.match(/<li><strong>/g).length, 4);
});

test('Replacing the only qualifying read shows both stages and the exact old and new coverage', async t => {
  const f = catalog(t);
  const pair = await f.connect(['read', 'script']);
  for (const [language, warning, then, next] of [
    ['en', 'Some actions appear twice', 'JavaScript could use', 'JavaScript can use'],
    ['es', 'Algunas acciones aparecen dos veces', 'JavaScript podía usar', 'JavaScript puede usar'],
    ['ja', '両方の一覧に表示', 'JavaScript で利用できた操作', 'JavaScript で利用できる操作'],
  ]) {
    const html = await (await f.consent(await f.choices(pair.access_token), ['doc', 'script'], 'allow',
      { 'Accept-Language': language })).text();
    assert.ok(html.includes(warning));
    assert.equal(html.includes('Archivos'), language === 'es');
    const removed = section(html, 'remove');
    const added = section(html, 'add');
    assert.ok(removed.includes(then + '</b><ul><li>read</li>'));
    assert.ok(added.includes(next + '</b><ul><li>Read &lt;document&gt;</li>'));
    assert.doesNotMatch(removed, /Read &lt;document&gt;/);
    assert.doesNotMatch(added, /<li>read<\/li>/);
    assert.doesNotMatch(removed + added, /<details/);
    assert.doesNotMatch(html, /data-review="keep"/);
  }
});

test('Existing program changes remain visible above unchanged details, including suspension and resumption', async t => {
  const f = catalog(t);
  const prior = await f.connect(['read', 'doc', 'script', 'mail']);
  const reduced = await f.review(['doc', 'script', 'mail'], prior.access_token);
  const [changed, details] = section(await reduced.text(), 'keep').split('<details');
  assert.match(changed, /JavaScript access changes.*Run JavaScript.*JavaScript will lose access to.*JavaScript can use.*Read &lt;document&gt;/);
  assert.match(changed, /Mail program.*JavaScript will lose access to.*No supported reads selected/);
  assert.match(details, /Read &lt;document&gt;/);
  assert.doesNotMatch(details, /Run JavaScript|Mail program/);
  const dormant = await f.connect(['doc', 'script', 'mail']);
  const resumed = section(await (await f.review(['doc', 'script', 'mail', 'read'], dormant.access_token)).text(), 'keep');
  const visible = resumed.split('<details')[0];
  assert.equal(visible.match(/read <em>New<\/em>/g).length, 2);
  assert.doesNotMatch(visible, /will lose access|No supported reads/);
});

test('Long replacements distinguish the same service across removals, additions and changed programs', async t => {
  const f = catalog(t);
  const ids = Array.from({ length: 28 }, (_, n) => 'sample.' + n);
  f.tenant.rights.push(...ids);
  f.rights.push(...ids.map(id => ({ ...f.rights[0], id, label: id })));
  f.restart();
  const prior = await f.connect(['read', 'script', 'doc']);
  const html = await (await f.review(['read', 'script', 'send', ...ids], prior.access_token)).text();
  for (const [key, action, count] of [
    ['remove', 'Remove immediately', 1], ['add', 'Add when the connection completes', 29],
    ['keep', 'JavaScript access changes', 1],
  ]) {
    const id = 'review-' + key + '-0';
    const name = 'Files &amp; &lt;folders&gt; (' + count + ')';
    assert.ok(html.includes(`href="#${id}" aria-label="${name} · ${action}"`));
    const group = section(html, key);
    assert.ok(group.includes(`<h3 id="${id}" tabindex="-1">`));
    assert.ok(group.includes(`${name}</span><small>${action}</small></h3>`));
    assert.equal(group.split('<details')[0].match(/<li><strong>/g).length, count);
  }
  assert.ok(html.includes('href="#review-unchanged">Unchanged (1)</a>'));
  assert.match(section(html, 'keep'), /JavaScript will lose access to.*Read &lt;document&gt;.*<details/);
  assert.doesNotMatch(html, /bad\(\)|onload|Files & <folders>/);
});

test('Generic clients retain flat, fully visible review when no service metadata is configured', async t => {
  const f = fixture(t);
  const prior = await f.connect(['read']);
  const html = await (await f.review(['read', 'file'], prior.access_token)).text();
  assert.match(html, /<h2>Add when the connection completes<\/h2><ul class="permissions"><li><strong>file/);
  assert.match(html, /<h2>Keep selection<\/h2><ul class="permissions"><li><strong>read/);
  assert.doesNotMatch(html, /class="service-group"|data-review="keep"|JavaScript can use/);
});

test('A full revocation keeps all actions inspectable by service and puts the receipt link first', async t => {
  const f = catalog(t);
  const selected = ['read', 'doc', 'script', 'mail'];
  for (let n = 0; n < 668; n++) {
    const id = 'sample.' + n;
    f.tenant.rights.push(id);
    f.rights.push({ ...f.rights[0], id, label: 'Sample ' + n });
    selected.push(id);
  }
  f.restart();
  const prior = await f.connect(selected);
  for (const [language, remove, warning, priorReads, unchanged] of [
    ['en', 'Remove immediately', 'will lose all access', 'JavaScript could use', 'Unchanged'],
    ['es', 'Quitar de inmediato', 'perderá todo el acceso', 'JavaScript podía usar', 'Sin cambios'],
    ['ja', 'すぐに削除', 'すぐにすべて失われます', 'JavaScript で利用できた操作', '変更なし'],
  ]) {
    const headers = { 'Accept-Language': language, Accept: 'text/html' };
    const review = await f.consent(await f.choices(prior.access_token), [], 'allow', headers);
    const html = await review.clone().text();
    const removed = section(html, 'remove');
    assert.ok(html.includes(warning) && html.indexOf(warning) < html.indexOf('data-review="remove"'));
    assert.ok(removed.startsWith('<h2>' + remove + ' (672)</h2><details class="service-group">'));
    assert.equal(removed.match(/<details class="service-group">/g).length, 2);
    assert.ok(removed.includes('(671)') && removed.includes('Mail (1)'));
    assert.ok(removed.includes(priorReads) && removed.includes('Read &lt;document&gt;'));
    assert.equal(removed.match(/<li><strong>/g).length, 672);
    assert.ok(!removed.includes(unchanged));
    assert.match(html, /<button name="decision" value="allow" class="destructive">/);
    if (language !== 'ja') {
      await f.consent(review, [], 'cancel', headers);
      assert.equal((await f.call(prior.access_token)).status, 200);
      continue;
    }
    const receipt = await (await f.consent(review, [], 'allow', headers)).text();
    assert.match(receipt, /<a class="return"[^>]+>Codex に戻る<\/a>\s*<h2>削除したアクセス権<\/h2>/);
    assert.equal(receipt.match(/<li><strong>/g).length, 672);
    assert.equal((await f.call(prior.access_token)).status, 401);
  }
});
