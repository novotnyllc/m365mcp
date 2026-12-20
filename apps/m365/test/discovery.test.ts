import assert from 'node:assert/strict';
import test from 'node:test';
import type { Grant, Right } from '@m365mcp/broker/src/oauth.ts';
import { rights as catalogRights } from '@m365mcp/graph/src/catalog.ts';
import { operations, rights, plan } from '@m365mcp/graph/src/mail.ts';
import { referenceExample, referencePattern } from '@m365mcp/graph/src/reference-format.ts';
import { programRight } from '../src/program-policy.ts';
import type { CursorStore } from '@m365mcp/graph/src/transport.ts';
import { searchOperation } from '@m365mcp/graph/src/search.ts';
import { extraReads } from '@m365mcp/graph/src/registry.ts';
import { createDiscovery, createWorkloadDiscovery, discover, discoveryOption, localizedGroup, localizedLabel, topics } from '../src/discovery.ts';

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
      if ('id' in example.args) {
        assert.equal(example.args.id, referenceExample);
        assert.ok(JSON.stringify(op.args).includes(JSON.stringify(referencePattern.source)));
        // The shape is valid, but no example can stand in for a resolved grant-bound reference.
        assert.throws(() => plan(op.op, example.args), { code: 'invalid_arguments' });
        assert.throws(() => plan(op.op, { ...example.args, id: 'messageId' }, { id: 'messageId' }), { code: 'invalid_arguments' });
        plan(op.op, example.args, { id: 'synthetic' });
      } else plan(op.op, example.args);
    }
  }
});

test('mail reference guidance uses only enabled sources and distinguishes guest reads from receipts', async () => {
  const store = storage();
  const operations = [
    ['mail.get', 'mail.list'], ['mail.thread', 'conversationId'], ['mail.children', 'mail.folders'],
    ['mail.folderMessages', 'mail.folders'], ['mail.move', 'destinationId'], ['mail.createReply', 'mail.list'],
    ['mail.editDraft', 'mail.list'],
  ] as const;
  for (const locale of ['en', 'es', 'ja']) {
    const guest = { en: 'Change receipts', es: 'recibos de cambios', ja: '変更の実行結果' }[locale]!;
    for (const [op, field] of operations) {
      const detail = await discover(grant([...catalogRights, programRight]), { op, locale }, store, true);
      bounded(detail, 12288);
      assert.ok(detail.includes(field) && detail.includes('10'));
      const { args } = JSON.parse(detail.split('example ')[1]!);
      assert.equal(args.id, referenceExample);
      if (op === 'mail.move') {
        assert.equal(args.destinationId, referenceExample);
        assert.match(detail, /Internet message ID, even for drafts|Internet estable, incluso en borradores|下書きでも、Outlook/);
        assert.match(detail, /before submission.*manually|antes de enviar.*manualmente|要求前.*手動/);
      }
      const reading = catalogRights.every(r => r.id !== op);
      assert.equal(detail.includes(guest), reading);
      const ordinary = await discover(grant([...catalogRights]), { op, locale }, store);
      assert.ok(!ordinary.includes(guest));
      if (!reading) {
        const action = catalogRights.find(r => r.id === op)!;
        const alone = await discover(grant([action], [read]), { op, locale }, store);
        assert.doesNotMatch(alone, /mail\.(list|search|folders|children)|JavaScript/);
        assert.match(alone, /completed change|cambio completado|完了した変更/);
      }
    }
  }
  const stale = { ...read, revision: '1' };
  await assert.rejects(discover(grant([stale, programRight]), { op: 'mail.get' }, store, true), { code: 'unavailable' });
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

async function browseAll(catalog: ReturnType<typeof createDiscovery>, current: Grant, topic?: string) {
  const store = storage();
  const pages = [await catalog.discover(current, { topic, locale: 'ja' }, store)];
  for (const page of pages) {
    bounded(page);
    for (const [, cursor] of page.matchAll(/^cursor ([A-Za-z0-9_-]{22,128})$/gm)) {
      assert.ok(pages.length <= 128, 'cursor quota');
      pages.push(await catalog.discover(current, { cursor }, store));
    }
  }
  return pages;
}

test('ten groups and hundreds of granular rights page through only eligible choices', async () => {
  const groups = ['mail', 'calendar', 'people', 'tasks', 'teams', 'meetings', 'files', 'excel', 'sharepoint', 'onenote'];
  const entries = groups.flatMap(group => Array.from({ length: 48 }, (_, i) => {
    const id = group + '.area.action' + i;
    return option(id, { en: id, es: id, ja: '長い表示名'.repeat(5) + i }, '項目', i % 2 ? 'share' : 'read');
  }));
  const subset = (n: number) => entries.filter((_, i) => i % 4 === n).map(o => o.right);
  const current = grant([...subset(0), ...subset(1)], subset(2));
  const catalog = createDiscovery(entries);
  const pages = await browseAll(catalog, current);
  for (const group of groups) {
    const section = pages[0]?.split('\n' + group + '\n')[1];
    assert.ok(section?.startsWith(group + '.') || section?.startsWith('on 24 off 12\ncursor '));
  }
  const lines = pages.join('\n').split('\n').filter(line => line.includes('.area.action'));
  const rows = new Map(lines.map(line => [line.split(' ')[0], line]));
  assert.equal(lines.length, current.eligible.length);
  for (const right of current.eligible) {
    const row = rows.get(right.id);
    assert.ok(row && row.includes(' ' + right.status));
    assert.equal(row.includes(right.id + '.topic'), right.status === 'on');
  }
  assert.deepEqual(catalog.topics(current), entries.filter((_, i) => i % 4 < 2).map(o => o.right.id + '.topic'));
  const reduced = createDiscovery(entries.filter((_, i) => i % 4 !== 3));
  assert.deepEqual(await browseAll(reduced, current), pages);
});

test('a single right spans hundreds of topics with complete standalone continuation rows', async () => {
  const actions = Array.from({ length: 360 }, (_, i) => ({
    ...calendar.actions[0]!, op: 'calendar.events.list' + i, topic: 'calendar.events.schedule' + i,
    signature: 'calendar.events.list' + i + '() -> ' + '欄'.repeat(520),
  }));
  const catalog = createDiscovery([{ ...calendar, actions }]);
  const current = grant([calendar.right]);
  const pages = await browseAll(catalog, current);
  assert.ok(pages.length > 1);
  const found = pages.flatMap(page => {
    assert.match(page, /calendar.read 予定表の読み取り on /);
    return page.match(/calendar\.events\.schedule\d+/g) ?? [];
  });
  assert.deepEqual(found, actions.map(a => a.topic));
  const ranked = await catalog.discover(current, { task: 'tomorrow’s meetings' }, storage());
  bounded(ranked);
  assert.ok(ranked.includes(actions[0]!.signature));
  assert.ok(!ranked.includes(actions[2]!.signature));
});

test('identical delegated scopes cannot substitute an effect, mode, limit or target', async () => {
  const share = option('files.team.share', { en: 'Share a team file', es: 'Compartir archivo', ja: '共有' },
    'share compartir 共有', 'share');
  share.right.mode = 'team';
  share.right.limits = { target: 'team' };
  const contract = { right: share.right, operation: share.actions[0]! };
  const catalog = createDiscovery([discoveryOption(contract)]);
  const store = storage();
  const op = contract.operation.op;
  const detail = await catalog.discover(grant([share.right]), { op }, store);
  assert.match(detail, /share Synthetic/);
  assert.match(detail, /Approval required/);
  for (const change of [{ effect: 'read' }, { scopes: [] }, { scopes: ['Other.Scope'] },
    { mode: 'personal' }, { limits: { target: 'personal' } }, { revision: 'stale' }]) {
    const stale = { ...share.right, ...change };
    for (const current of [grant([stale]), { ...grant([share.right]), rights: [stale] }]) {
      assert.deepEqual(catalog.topics(current), []);
      await assert.rejects(catalog.discover(current, { op }, store), { code: 'unavailable' });
    }
  }
  assert.throws(() => createDiscovery([{ ...share, right: { ...share.right, effect: 'read' } }]));
  assert.throws(() => createDiscovery([share, share]));
  assert.throws(() => createDiscovery([share, { ...calendar, actions: [{ ...calendar.actions[0]!, op }] }]));
});

test('overlapping action terms require the relevant workload before suggesting any change', async () => {
  const terms = 'share compartir 共有';
  const team = option('files.team.share', { en: 'Share team file', es: 'Compartir archivo de equipo', ja: 'チーム共有' }, terms, 'share');
  const own = option('files.own.share', { en: 'Share own file', es: 'Compartir archivo personal', ja: '個人共有' }, terms, 'share');
  const catalog = createDiscovery([{ ...team, context: 'team equipo チーム' }, { ...own, context: 'personal 個人' }]);
  const current = grant([own.right], [team.right]);
  for (const [locale, task] of [['en', 'Share a team file'], ['es', 'Compartir con el equipo'], ['ja', 'チームに共有して']] as const) {
    const result = await catalog.discover(current, { task, locale }, storage());
    assert.match(result, /files.team.share .* off/);
    assert.doesNotMatch(result, /own|perform|intentId/);
  }
  const duplicateLabel = createDiscovery([own, { ...team, labels: own.labels }]);
  assert.match(await duplicateLabel.discover(current, { task: own.labels.en }, storage()), /Clarify/);
  const ambiguous = await catalog.discover(current, { task: 'share personal and team files' }, storage());
  assert.match(ambiguous, /Clarify/);
  assert.doesNotMatch(ambiguous, /perform|reconnect/);
});

test('weak matches and stale hints cannot surface a change without the right action', async () => {
  const store = storage();
  const current = grant([read], catalogRights.filter(r => r.effect !== 'read'));
  for (const task of ['What did Pat send me?', 'Show me a file', 'mail.unregistered']) {
    await assert.rejects(discover(current, { task }, store), { code: 'unavailable' });
  }
  assert.match(await discover(current, { task: 'File this invoice' }, store), /File mail off/);
  const narrow = createDiscovery([{ ...send, terms: 'post', actions: send.actions.map(a => ({ ...a, terms: 'post' })) }]);
  assert.doesNotMatch(await narrow.discover(grant([read, send.right]), { task: 'Show sent mail' }, store),
    /mail.send|intentId/);
});

test('ambiguous draft requests need clarification and action verbs distinguish the three choices', async () => {
  const off = grant([read], catalogRights.filter(r => r.effect !== 'read'));
  for (const [locale, task, option] of [
    ['es', 'Prepara un borrador para el viernes', 'mail.createDraft'],
    ['en', 'Correct the spelling in a draft', 'mail.editDraft'],
    ['ja', '明日の件で返信の下書きを作成して', 'mail.createReply'],
  ] as const) {
    const answer = await discover(off, { locale, task }, storage());
    assert.ok(answer.includes(option + ' '));
    assert.doesNotMatch(answer, /intentId|\(/);
  }
  assert.match(await discover(off, { task: 'A draft please' }, storage()), /Clarify/);
  assert.doesNotMatch(await discover(grant(), { task: 'A draft email' }, storage()), /Clarify|reconnect/);
});

test('operation details name only currently reachable producers, including in localized examples', async () => {
  const { extraReads, extraChanges } = await import('@m365mcp/graph/src/registry.ts');
  const entries = [...extraReads, ...extraChanges];
  const catalog = createDiscovery(entries.map(discoveryOption));
  function right(id: string) {
    const entry = entries.find(item => item.right.id === id);
    assert.ok(entry);
    return entry.right;
  }
  const producer = right('tasks.planner.assigned');
  const alternate = right('tasks.planner.myDay');
  const store = storage();
  for (const op of ['tasks.planner.task', 'tasks.planner.renameTask']) {
    const consumer = right(op);
    for (const locale of ['en', 'es', 'ja']) {
      const current = grant([producer, consumer], [alternate]);
      const detail = await catalog.discover(current, { op, locale }, store);
      assert.match(detail, /Reference from tasks\.planner\.assigned"/);
      assert.doesNotMatch(detail, /myDay|planTasks|bucketTasks/);
      assert.match(detail, /"plannerTaskId":"ref_/);
      const both = await catalog.discover(grant([producer, alternate, consumer]), { op, locale }, store);
      assert.match(both, /Reference from tasks\.planner\.assigned or tasks\.planner\.myDay"/);
      await assert.rejects(catalog.discover(grant([consumer]), { op, locale }, store), { code: 'unavailable' });
    }
  }
  const recursive = 'files.drive.item.children.list';
  const roots = 'files.drive.root.children.list';
  const drives = right('files.drives.list');
  const current = grant([drives, right(roots), right(recursive)]);
  const detail = await catalog.discover(current, { op: recursive }, store);
  assert.match(detail, /Reference from files\.drive\.root\.children\.list"/);
  assert.doesNotMatch(detail, /or files\.drive\.item\.children\.list/);
  const cycle = grant([drives, right(recursive)]);
  assert.ok(!(await catalog.discover(cycle, {}, store)).includes(recursive));
  const move = catalogRights.find(r => r.id === 'mail.move');
  assert.ok(move);
  const moveOnly = await discover(grant([move]), { op: move.id }, store);
  assert.doesNotMatch(moveOnly, /mail\.folders|mail\.children/);
  assert.match(moveOnly, /destinationId/);
});

test('staged search only advertises selected, reachable sources with their own argument hints', async () => {
  const registered = extraReads.filter(c => ['files.drives.list', 'files.drive.root.children.list', 'mail.notes.list'].includes(c.operation.op));
  const find = (id: string) => {
    const entry = registered.find(c => c.operation.op === id);
    assert.ok(entry);
    return entry.right;
  };
  const drives = find('files.drives.list');
  const files = find('files.drive.root.children.list');
  const notes = find('mail.notes.list');
  const staged = createWorkloadDiscovery(registered.map(discoveryOption), g => searchOperation(g, registered));
  const store = storage();
  const op = 'search.permitted';
  const selected = grant([read, drives, files], [notes]);
  assert.deepEqual(staged.topics(selected), ['mail.messages', 'mail.folders', 'files.drives', 'files.drive']);
  for (const [locale, task] of [['en', 'Search across sources'], ['es', 'Buscar en varias fuentes'], ['ja', '横断検索']] as const) {
    const detail = await staged.discover(selected, { op, locale }, store, true);
    bounded(detail, 12288);
    for (const id of ['mail.search', drives.id, files.id]) assert.ok(detail.includes(id));
    assert.doesNotMatch(detail, /mail\.notes|mail\.programs|JavaScript|intentId/);
    assert.match(detail, /native/);
    assert.match(detail, /scan/);
    const example = JSON.parse(detail.split('example ')[1]!);
    assert.equal(example.rev, selected.rev);
    assert.equal(example.op, op);
    assert.equal(example.args.sources[0].op, 'mail.search');
    const answer = await staged.discover(selected, { task, locale }, store);
    assert.match(answer, /search\.permitted\(/);
    assert.doesNotMatch(answer, /mail\.notes/);
    bounded(answer);
  }
  assert.match(await staged.discover(selected, {}, store), /search\.permitted/);
  assert.match(await staged.discover(selected, { topic: 'files.drive' }, store), /search\.permitted\(/);
  assert.doesNotMatch(await staged.discover(selected, { topic: 'mail.folders' }, store), /search\.permitted/);
  assert.doesNotMatch(await staged.discover(selected, { task: 'Find unread mail' }, store), /search\.permitted/);
  assert.doesNotMatch(await discover(selected, {}, store), /search\.permitted/);
  const onlyFiles = await staged.discover(grant([drives]), { op }, store);
  assert.doesNotMatch(onlyFiles, /mail\.search|mail\.notes|root\.children/);
  assert.ok(onlyFiles.includes(drives.id));
  for (const denied of [grant([]), grant([], [read]), grant([files]), grant([], [], [notes]),
    grant([{ ...drives, revision: 'stale' }]), { ...grant([drives]), eligible: [] }]) {
    await assert.rejects(staged.discover(denied, { op }, store), { code: 'unavailable' });
    assert.doesNotMatch(await staged.discover(denied, {}, store), /search\.permitted/);
  }
  await assert.rejects(discover(selected, { task: 'Search across sources' }, store), { code: 'unavailable' });
  const stale = createWorkloadDiscovery([], () => searchOperation(selected, registered));
  await assert.rejects(stale.discover(grant(), { op }, store), { code: 'unavailable' });
});

test('discovery continuations bind staged search coverage and recheck on release', async () => {
  const options = extraReads.map(discoveryOption);
  const staged = createWorkloadDiscovery(options, g => searchOperation(g, extraReads));
  const limited = createWorkloadDiscovery(options, g => searchOperation(g, []));
  const store = storage();
  const current = grant([read, ...extraReads.map(c => c.right)]);
  for (const locale of ['en', 'es', 'ja']) {
    bounded(await staged.discover(current, { task: 'search.permitted', locale }, store));
    bounded(await staged.discover(current, { op: 'search.permitted', locale }, store), 12288);
  }
  const cursor = continuation(await staged.discover(current, { locale: 'ja' }, store));
  await assert.rejects(limited.discover(current, { cursor }, store), { code: 'invalid_cursor' });
  await assert.rejects(staged.discover({ ...current, lineage: 'other' }, { cursor }, store), { code: 'invalid_cursor' });
  await assert.rejects(staged.discover(current, { cursor }, storage()), { code: 'invalid_cursor' });
  let revoked = false;
  const revokedDuringSearch = createWorkloadDiscovery(options, g => {
    const result = searchOperation(g, extraReads);
    revoked = true;
    return result;
  });
  await assert.rejects(revokedDuringSearch.discover({
    ...current, recheck() { if (revoked) throw new Error('revoked'); },
  }, { op: 'search.permitted' }, store), /revoked/);
});

test('a mixed dependency is named only when the complete action is selectable', async () => {
  const dependent = option('tasks.combined', { en: 'Combined', es: 'Conjunto', ja: '複合' }, 'combined', 'write');
  dependent.right.requiresRights = [planner.right.id];
  const catalog = createWorkloadDiscovery([planner, dependent]);
  const op = dependent.actions[0]!.op;
  const store = storage();
  const missing = grant([dependent.right]);
  assert.deepEqual(catalog.topics(missing), []);
  assert.doesNotMatch(await catalog.discover(missing, {}, store), /tasks\./);
  await assert.rejects(catalog.discover(missing, { op }, store), { code: 'unavailable' });
  const complete = grant([dependent.right, planner.right]);
  assert.match(await catalog.discover(complete, { op }, store), /requires tasks\.combined .* tasks\.planner/);
});

test('program hints require the exact enabled topic, active read and runtime admission', async () => {
  const contract = extraReads.find(c => c.operation.op === 'calendar.groups.list')!;
  const other = extraReads.find(c => c.operation.op === 'calendar.personal.default')!;
  const choice = discoveryOption(contract);
  const right = { ...contract.right, id: contract.operation.topic + '.programs', scopes: [],
    mode: 'program' as const, requiresAny: [[contract.right.id]] };
  const additions = [choice, discoveryOption(other),
    { right, actions: [], terms: 'javascript js', labels: choice.labels }];
  const allowed = createWorkloadDiscovery(additions, undefined, () => true);
  const current = grant([right, contract.right, other.right, ...catalogRights]);
  const detail = (catalog: typeof allowed, selected = current, enabled = true, op = contract.operation.op) =>
    catalog.discover(selected, { op }, storage(), enabled);
  const text = await detail(allowed);
  assert.match(text, /read\(op:"calendar.groups.list"/);
  assert.doesNotMatch(text, /proposal|intentId/);
  bounded(text, 12288);
  for (const result of [
    await detail(allowed, current, false), await detail(allowed, current, true, other.operation.op),
    await detail(allowed, grant([contract.right], [right])),
    await detail(allowed, grant([contract.right, { ...right, revision: 'stale' }])),
    await detail(createWorkloadDiscovery(additions, undefined, () => false)),
    await detail(createWorkloadDiscovery(additions)),
  ]) assert.doesNotMatch(result, /JavaScript|Promise/);
});

test('staged changes alone never unlock the mail program proposal hint', async () => {
  const { programRight } = await import('../src/program-policy.ts');
  const catalog = createWorkloadDiscovery([edit]);
  const detail = (enabled: Right[]) =>
    catalog.discover(grant([read, programRight, edit.right, ...enabled]), { op: 'mail.list' }, storage(), true);
  assert.doesNotMatch(await detail([]), /proposal|intentId/);
  assert.match(await detail(catalogRights.slice(1)), /proposal .*mail-only reads/);
});
