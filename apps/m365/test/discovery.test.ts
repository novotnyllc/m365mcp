import assert from 'node:assert/strict';
import test from 'node:test';
import type { Grant, Right } from '@m365mcp/broker/src/oauth.ts';
import { operations, rights, plan } from '@m365mcp/graph/src/mail.ts';
import type { CursorStore } from '@m365mcp/graph/src/transport.ts';
import { createDiscovery, discover, localizedGroup, localizedLabel, topics } from '../src/discovery.ts';

type Option = Parameters<typeof createDiscovery>[0][number];
function option(id: string, labels: Option['labels'], terms: string, effect = 'read'): Option {
  const right = { ...rights[0], id, label: labels.en, effect, scopes: ['Tasks.ReadWrite'] };
  const op = id + '.perform';
  const topic = id + '.topic';
  return { right, labels, terms, actions: [{
    ...operations[0]!, right: id, topic, effect, op, terms, label: labels, example: {},
    signature: op + '() -> {}', source: 'Synthetic',
  }] };
}

const read = rights[0];
const calendar = option('calendar.read', { en: 'Read Calendar', es: 'Leer calendario', ja: '予定表の読み取り' },
  'calendar meetings meeting appointments calendario reunión reuniones citas 会議 予定');
const send = option('mail.send', { en: 'Send mail', es: 'Enviar correo', ja: 'メールの送信' },
  'send enviar envía 送信 送って', 'send');
const todo = option('tasks.todo', { en: 'Edit To Do', es: 'Editar To Do', ja: 'To Do の編集' }, 'todo to_do', 'write');
const planner = option('tasks.planner', { en: 'Read Planner', es: 'Leer Planner', ja: 'Planner の読み取り' }, 'planner');
const edit = option('tasks.edit', { en: 'Edit Planner', es: 'Editar Planner', ja: 'Planner の編集' },
  'edit update editar modifica 編集', 'write');
edit.context = 'planner';
const hidden = option('secret.read', { en: 'Secret', es: 'Secreto', ja: '秘密' }, 'secret invoice');
const directory = createDiscovery([calendar, send, todo, planner, edit, hidden]);
function grant(on: Right[] = [read], off: Right[] = [], pending: Right[] = []): Grant {
  return {
    lineage: 'a', generation: 1, revision: 1, policyVersion: '1', profileId: 'profile',
    rev: 'opaque', identity: { tid: 't', oid: 'o', name: 'Name' }, clientId: 'client',
    rights: on,
    eligible: [
      ...on.map(r => ({ ...r, status: 'on' as const })),
      ...off.map(r => ({ ...r, status: 'off' as const })),
      ...pending.map(r => ({ ...r, status: 'admin-pending' as const })),
    ],
    recheck() {},
    dispatch() { throw new Error('unexpected workload'); },
    approvalLink() { throw new Error('unexpected approval'); },
  };
}

// Deliberately ignore lineage here to exercise discovery's own binding.
function storage(): CursorStore {
  const values = new Map<string, string>();
  return {
    async put(_lineage, value, expiresAt, recheck) {
      assert.ok(expiresAt <= Date.now() + 600_000);
      recheck();
      const key = String(values.size).padStart(128, '_');
      values.set(key, value);
      return key;
    },
    async get(_lineage, cursor) { return values.get(cursor); },
  };
}

function bounded(text: string, limit = 4096) {
  const frame = { jsonrpc: '2.0', id: 'x'.repeat(128), result: { content: [{ type: 'text', text }] } };
  assert.ok(Buffer.byteLength(JSON.stringify(frame)) < limit);
}

test('mail signatures and details match real argument validation without invoking Graph', async () => {
  const store = storage();
  assert.deepEqual(topics(grant()), ['mail.messages', 'mail.folders']);
  for (const topic of topics(grant())) {
    const page = await discover(grant(), { topic }, store);
    bounded(page);
    assert.match(page, /^rev opaque/);
    for (const op of operations.filter(o => o.topic === topic)) {
      assert.ok(page.includes(op.signature));
      const detail = await discover(grant(), { op: op.op }, store);
      bounded(detail, 12288);
      assert.ok(detail.includes(JSON.stringify(op.args)));
      assert.match(detail, /Mail.Read/);
      assert.doesNotMatch(detail, /Promise|JavaScript/);
      const example = JSON.parse(detail.split('example ')[1]!);
      assert.equal(example.op, op.op);
      plan(op.op, example.args);
    }
  }
});

test('each localized operation label ranks its authorized signature first', async () => {
  const store = storage();
  for (const action of operations) {
    for (const [locale, task] of Object.entries(action.label)) {
      const result = await discover(grant(), { task, locale }, store);
      assert.ok(result.split('\n')[1]?.startsWith(action.signature), task);
    }
  }
  const mixed = await discover(grant(), { task: '  VER MENSAJES  ', locale: 'ja' }, store);
  assert.match(mixed, /^rev opaque\nmail\.list\(/);
  await assert.rejects(discover(grant([]), { task: 'Ver mensajes' }, store), { code: 'unavailable' });
  const off = await discover(grant([], [read]), { task: 'Ver mensajes' }, store);
  assert.match(off, /mail.read Read mail off/);
  assert.doesNotMatch(off, /mail\.list|Outlook/);
});

test('ranked first three across languages, including unsegmented and mixed prompts', async () => {
  const tasks = [
    ['search', 'Find invoice matches', 'Busca las facturas', '請求書を探して'],
    ['get', 'Read message body', 'Leer el texto del mensaje', 'メール本文を読んで'],
    ['unread', 'Show unread mail', 'Mensajes sin leer', '未読メールを見せて'],
    ['thread', 'Open conversation', 'Ver el hilo', 'スレッド内のメール'],
    ['list', 'Latest messages', 'Correos recientes', '最新メール'],
    ['folders', 'List folders', 'Lista de carpetas', 'フォルダー一覧'],
    ['children', 'List child folders', 'Ver subcarpetas', 'サブフォルダー'],
    ['folderMessages', 'Messages in a folder', 'Mensajes de una carpeta', 'フォルダー内のメール'],
  ] as const;
  for (const [op, en, es, ja] of tasks) {
    for (const [locale, task] of Object.entries({ en, es, ja })) {
      const result = await directory.discover(grant([read], [send.right, calendar.right]), { task, locale }, storage());
      assert.ok(result.includes('mail.' + op + '('), task);
      assert.ok(result.split('\n').length <= 4);
      assert.doesNotMatch(result, /off|admin-pending|reconnect/i);
      bounded(result);
    }
  }
  assert.match(await discover(grant(), { task: '未読 emails', locale: 'es-MX' }, storage()), /mensajes sin leer/);
});

test('cached topic list still reaches new localized choices and only the relevant reconnect step', async () => {
  const store = storage();
  const live = grant([read], [calendar.right, send.right]);
  assert.deepEqual(topics(grant()), directory.topics(live));
  for (const [locale, task, reconnect] of [
    ['en-US', 'What meetings do I have tomorrow?', 'reconnect'],
    ['es', '¿Qué reuniones tengo mañana?', 'vuelve a conectar'],
    ['ja', '明日の会議は何ですか', '再接続'],
  ] as const) {
    const label = directory.localizedLabel(calendar.right, locale);
    const summary = await directory.discover(live, { locale }, store);
    assert.ok(summary.includes(label));
    assert.ok(summary.includes(localizedLabel(read, locale)));
    const result = await directory.discover(live, { task, locale }, store);
    assert.ok(result.includes(label));
    assert.ok(result.includes(reconnect));
    assert.doesNotMatch(result, /mail\.|perform|https?:|Tasks.ReadWrite/);
  }
  const sending = await directory.discover(live, { task: 'Send a new email to Pat' }, store);
  assert.match(sending, /Send mail off/);
  assert.doesNotMatch(sending, /calendar|mail.read|perform/);
  const pending = await directory.discover(grant([read], [], [send.right]), { task: 'Enviar correo', locale: 'es' }, store);
  assert.match(pending, /admin-pending.*\n.*administrador/);
  assert.doesNotMatch(pending, /perform|selecciónala/);
  const changed = grant([calendar.right], [read]);
  assert.deepEqual(directory.topics(changed), ['calendar.read.topic']);
  await assert.rejects(directory.discover(changed, { op: 'mail.search' }, store), { code: 'unavailable' });
});

test('shared scope does not grant sibling actions or expose forbidden and unknown contracts', async () => {
  const current = grant([todo.right, planner.right], [edit.right]);
  const store = storage();
  assert.deepEqual(directory.topics(current), ['tasks.todo.topic', 'tasks.planner.topic']);
  const summary = await directory.discover(current, {}, store);
  assert.match(summary, /tasks.todo.topic/);
  assert.match(summary, /tasks.planner.topic/);
  assert.doesNotMatch(summary, /secret|tasks.edit.topic/);
  const result = await directory.discover(current, { task: 'Edit a Planner task' }, store);
  assert.match(result, /Edit Planner off/);
  assert.doesNotMatch(result, /tasks.todo|tasks.planner|perform/);
  await assert.rejects(directory.discover(current, { task: 'Edit a spreadsheet' }, store), { code: 'unavailable' });
  for (const id of ['tasks.edit', 'secret.read', 'unknown.read']) {
    for (const query of [{ op: id + '.perform' }, { topic: id + '.topic' }, { task: id + '.perform' }]) {
      await assert.rejects(directory.discover(current, query, store), { code: 'unavailable' });
    }
  }
});

const transcript = option('meetings.transcript',
  { en: 'Read transcripts', es: 'Leer transcripciones', ja: '文字起こしの読み取り' }, 'transcripts transcripciones 文字起こし');
const others = ['people', 'tasks', 'teams', 'files', 'excel', 'sharepoint', 'onenote', 'meetings'].map(name =>
  option(name + '.read', { en: name, es: name, ja: '項目'.repeat(18) }, name));
const expanded = [calendar, ...others,
  option('meetings.records', { en: 'Records', es: 'Grabaciones', ja: '録画'.repeat(18) }, 'records'),
  transcript];
const upgraded = grant([read], expanded.map(o => o.right));

function continuation(page: string) {
  const cursor = /^cursor ([A-Za-z0-9_-]{22,128})$/m.exec(page)?.[1];
  assert.ok(cursor);
  return cursor;
}

test('all ten groups fit; localized page two survives cached schema, not grant or metadata changes', async () => {
  const store = storage();
  const catalog = createDiscovery(expanded);
  const first = await catalog.discover(upgraded, { locale: 'ja-JP' }, store);
  bounded(first);
  for (const name of ['mail', 'calendar', ...others.map(o => o.labels.en)]) {
    assert.ok(first.includes('\n' + name + '\n'), name);
  }
  assert.doesNotMatch(first, /文字起こし/);
  const cursor = continuation(first.slice(first.indexOf('\nmeetings\n')));
  const second = await catalog.discover(upgraded, { cursor }, store);
  bounded(second);
  assert.match(second, /文字起こしの読み取り off/);
  assert.match(second, /再接続/);
  assert.doesNotMatch(second, /perform|\.topic|mail.read|calendar/);
  const renamed = { ...calendar, labels: { ...calendar.labels, es: 'Otro' } };
  await assert.rejects(createDiscovery([renamed, ...expanded.slice(1)]).discover(upgraded, { cursor }, store),
    { code: 'invalid_cursor' });
  const withHidden = createDiscovery([hidden, ...expanded]);
  assert.equal(await withHidden.discover(upgraded, { cursor }, store), second);
  assert.equal(await withHidden.discover(upgraded, { locale: 'ja' }, storage()), first);
  for (const change of [
    { rev: 'other' }, { policyVersion: '2' }, { generation: 2 }, { revision: 2 }, { lineage: 'b' },
    { clientId: 'other' }, { identity: { ...upgraded.identity, tid: 'other' } },
    { eligible: upgraded.eligible.slice(0, -1) }, { rights: [] },
  ]) {
    await assert.rejects(catalog.discover({ ...upgraded, ...change }, { cursor }, store), { code: 'invalid_cursor' });
  }
  await assert.rejects(catalog.discover(upgraded, { cursor, locale: 'es' }, store), { code: 'invalid_cursor' });
  await assert.rejects(catalog.discover(upgraded, { cursor: 'a'.repeat(22) }, store), { code: 'invalid_cursor' });
});

test('large topics page without losing or repeating signatures and oversize detail fails closed', async () => {
  const large = { ...calendar, actions: Array.from({ length: 30 }, (_, i) => ({
    ...calendar.actions[0]!, op: 'event.' + i, signature: 'event.' + i + '() -> ' + '欄'.repeat(60),
    args: { description: '欄'.repeat(4096) },
  })) };
  const catalog = createDiscovery([large]);
  const store = storage();
  const current = grant([large.right]);
  let page = await catalog.discover(current, { topic: 'calendar.read.topic' }, store);
  const found: string[] = [];
  for (;;) {
    bounded(page);
    found.push(...page.match(/event\.\d+/g) ?? []);
    assert.ok(found.length <= 30);
    if (!page.includes('\ncursor ')) break;
    page = await catalog.discover(current, { cursor: continuation(page) }, store);
  }
  assert.deepEqual(found, large.actions.map(a => a.op));
  await assert.rejects(catalog.discover(current, { op: 'event.1' }, store), { code: 'too_large' });
});

test('recheck at cursor commit and after load blocks release after withdrawal', async () => {
  const catalog = createDiscovery(expanded);
  const store = storage();
  const cursor = continuation(await catalog.discover(upgraded, { locale: 'ja' }, store));
  let revoked = false;
  const current = { ...upgraded, recheck() { if (revoked) throw new Error('revoked'); } };
  await assert.rejects(catalog.discover(current, { cursor }, {
    ...store, async get(...args) { revoked = true; return store.get(...args); },
  }), /revoked/);
  revoked = false;
  await assert.rejects(catalog.discover(current, { locale: 'ja' }, {
    ...store, async put(...args) { revoked = true; return store.put(...args); },
  }), /revoked/);
});

test('disabled mail exposes only a consent option and incompatible revisions expose nothing', async () => {
  const off = grant([], [read]);
  const store = storage();
  assert.deepEqual(topics(off), []);
  const answer = await discover(off, { task: '未読メール', locale: 'ja' }, store);
  assert.match(answer, /メールの読み取り off/);
  assert.doesNotMatch(answer, /Mail.Read|mail.unread|mail.messages|Outlook/);
  const stale = grant([{ ...read, revision: 'old' }]);
  assert.equal(await discover(stale, {}, store), await discover(grant([]), {}, store));
  for (const current of [stale, off, grant([], [], [read])]) {
    await assert.rejects(discover(current, { op: 'mail.unread' }, store), { code: 'unavailable' });
    await assert.rejects(discover(current, { topic: 'mail.messages' }, store), { code: 'unavailable' });
  }
});

test('workload headings share labels across task subgroups and resolve regional locales', () => {
  assert.equal(localizedGroup(read, 'es-MX'), 'Correo');
  assert.equal(localizedGroup(todo.right, 'ja-JP'), 'タスク');
  assert.equal(localizedGroup(planner.right, 'ja'), localizedGroup(todo.right, 'ja'));
  assert.equal(localizedGroup(calendar.right, 'fr'), 'Calendar');
  assert.equal(localizedGroup(hidden.right, 'es'), 'secret');
});
