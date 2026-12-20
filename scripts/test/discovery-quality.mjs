import assert from "node:assert/strict";
import { encode } from "gpt-tokenizer/encoding/o200k_base";
import { extraReads, extraChanges } from "@m365mcp/graph/src/registry.ts";
import { removalRight } from "@m365mcp/graph/src/mail-effect-contracts.ts";
import { describeChoice } from "../../apps/m365/src/consent.ts";
import { operations, rights } from "@m365mcp/graph/src/catalog.ts";
import { operations as reads, rights as readRights } from "@m365mcp/graph/src/mail.ts";
import { createDiscovery, createWorkloadDiscovery, discoveryOption, discover, topics } from "../../apps/m365/src/discovery.ts";
import { mcp } from "../../apps/m365/src/mcp.ts";
import { wireSession } from "./context-budget.mjs";
import { message, topicSchema } from "../../apps/m365/src/tools.ts";

// Independent user requests. Never generate prompts from labels or search terms.
const scenarios = [
  ["mail.search", "Find the receipt for my hotel", "Busca el recibo del hotel", "ホテルの領収書を探して"],
  ["mail.unread", "What's still unread in my inbox?", "¿Qué correos tengo sin leer?", "受信箱に未読メールはある？"],
  ["mail.thread", "Show the rest of this email conversation", "Quiero ver el hilo completo del correo", "このメールのスレッドを全部見せて"],
  ["mail.list", "What are my latest emails?", "¿Cuáles son mis correos más recientes?", "最新のメールを見せて"],
  ["mail.get", "Open the body of this message", "Abre el cuerpo de este mensaje", "このメールの本文を開いて"],
  ["mail.folders", "Which folders do I have in Outlook?", "¿Qué carpetas tengo en Outlook?", "Outlookのフォルダーを教えて"],
  ["mail.move", "Move this message to Receipts", "Mueve este mensaje a Recibos", "このメールを領収書フォルダーに移動して"],
  ["mail.createDraft", "Compose an email about the trip", "Redacta un correo sobre el viaje", "旅行についてメールの下書きを作成して"],
  ["mail.send", "Send a new email to Pat about lunch", "Envía un correo nuevo a Pat sobre el almuerzo", "Patにランチの件で新規メールを送って"],
  ["mail.editDraft", "Shorten the draft I started", "Acorta el borrador que empecé", "書きかけの下書きを短くして"],
  ["mail.attachments.list", "What attachments came with this email?", "¿Qué archivos adjuntos tiene este correo?", "このメールに何が添付されている？"],
  ["mail.rules.list", "Which inbox rules are set up?", "¿Qué reglas tengo en la bandeja de entrada?", "受信トレイのルールを確認したい"],
  ["mail.settings.replies", "Is my out of office message turned on?", "¿Tengo activadas las respuestas automáticas?", "不在時の自動応答はオン？"],
  ["mail.categories.list", "Which color categories can I use in Outlook?", "¿Qué categorías de color hay en Outlook?", "Outlookで使える色分類を教えて"],
  ["tasks.todo.lists", "Which lists do I have in To Do?", "¿Qué listas tengo en To Do?", "To Doのリストを全部見せて"],
  ["tasks.todo.tasks", "Show what's on my To Do shopping list", "¿Qué tareas hay en mi lista de compras de To Do?", "To Doの買い物リストにあるタスクを見せて"],
  ["tasks.todo.checklist", "Which checklist steps are on this To Do task?", "¿Qué pasos tiene esta tarea de To Do?", "このTo Doタスクのチェックリストを見せて"],
  ["tasks.planner.assigned", "Which Planner tasks are assigned to me?", "¿Qué tareas de Planner tengo asignadas?", "Plannerで私に割り当てられたタスクは？"],
  ["tasks.planner.buckets", "Which buckets are in this Planner plan?", "¿Qué depósitos tiene este plan de Planner?", "このPlannerプランのバケットを見せて"],
  ["tasks.planner.comments", "Show the comments on this Planner task", "¿Qué comentarios tiene esta tarea de Planner?", "このPlannerタスクのコメントを教えて"],
  ["teams.joined", "Which teams am I a member of?", "¿A qué equipos pertenezco?", "参加しているチームはどれ？"],
  ["teams.channels", "Which channels are in this team?", "¿Qué canales tiene este equipo?", "このチームのチャネルを教えて"],
  ["teams.chatMessages", "What was said in this Teams chat?", "Muéstrame los mensajes de este chat de Teams", "このTeamsチャットのメッセージを見せて"],
  ["teams.replies", "Show replies to this channel post", "¿Qué respuestas tiene esta publicación del canal?", "このチャネル投稿への返信を見せて"],
  ["meetings.transcripts.list", "Do we have a transcript of the meeting?", "¿Hay una transcripción de la reunión?", "会議の文字起こしは残ってる？"],
  ["meetings.recordings.list", "Was this meeting recorded?", "¿Hay grabaciones de esta reunión?", "この会議の録画はある？"],
  ["meetings.attendance.records", "Who attended the meeting according to this report?", "¿Quién asistió a la reunión según el informe?", "このレポートで会議の出席者を確認したい"],
  ["files.drives.list", "Which drives can I access?", "¿A qué unidades tengo acceso?", "利用できるドライブを確認したい"],
];

function grant(name, selected, disabled = [], pending = []) {
  return {
    identity: { tid: name, oid: "subject", name: "佐藤".repeat(40), nickname: name.padEnd(80, "社") },
    lineage: name, generation: 1, revision: 1, policyVersion: "1", profileId: name,
    clientId: "quality", rev: name.padEnd(43, "x"), rights: selected,
    eligible: [
      ...selected.map(r => ({ ...r, status: "on" })),
      ...disabled.map(r => ({ ...r, status: "off" })),
      ...pending.map(r => ({ ...r, status: "admin-pending" })),
    ],
    recheck() {},
    dispatch() { assert.fail("Discovery issued a workload request"); },
    approvalLink() { assert.fail("Discovery requested approval"); },
  };
}

const catalog = createDiscovery(extraReads.map(discoveryOption));
const expanded = {
  directory: catalog, current: grant("compiled", [...readRights, ...extraReads.map(c => c.right)]),
  actions: [...reads, ...extraReads.map(c => c.operation)],
};
const mail = { directory: { discover, topics }, current: grant("mail", rights), actions: operations };

async function score({ directory, current, actions }, locale, prompts) {
  const allowed = new Set(actions.map(a => a.op));
  const misses = [];
  let first = 0;
  for (const [expected, task] of prompts) {
    let candidates = [];
    try {
      const text = await directory.discover(current, { task, locale }, {});
      assert.equal(text.split("\n")[0], "rev " + current.rev);
      candidates = Array.from(text.matchAll(/^([\w.-]+)\(/gm), m => m[1]);
      assert.ok(candidates.length <= 3 && candidates.every(id => allowed.has(id)));
    } catch (error) {
      if (error.code !== "unavailable") throw error;
    }
    if (candidates[0] === expected) first++;
    if (!candidates.includes(expected)) misses.push({ expected, candidates });
  }
  const hits = prompts.length - misses.length;
  return { first, hits, total: prompts.length, pass: 10 * hits >= 9 * prompts.length, misses };
}

// Original top-three counts, frozen before any tuning. A baseline is not a passing threshold.
export const baseline = {
  mail: { total: 10, en: 10, es: 7, ja: 9 },
  compiled: { total: 24, en: 19, es: 21, ja: 18 },
};

async function listing({ current, directory }) {
  const session = wireSession(request => mcp(request, current, {}, {}));
  const list = await session.rpc("tools/list");
  assert.deepEqual(list.tools.map(t => t.name), ["get_me", "microsoft365_discover", "microsoft365_execute"]);
  // Project only the topic hint from the offline catalog. The live MCP handler remains unchanged.
  list.tools[1].inputSchema.properties.topic = topicSchema(directory.topics(current));
  return list;
}

async function cohorts() {
  const results = [];
  const cached = await listing({ directory: mail.directory, current: grant("old", readRights) });
  for (const fixture of [mail, expanded]) {
    const { actions, current } = fixture;
    const cold = await listing(fixture);
    for (const [i, locale] of ["en", "es", "ja"].entries()) {
      const prompts = scenarios.filter(([op]) => actions.some(a => a.op === op)).map(row => [row[0], row[i + 1]]);
      const labels = actions.map(action => [action.op, action.label[locale]]);
      assert.ok(prompts.every(([, task]) => !labels.some(([, label]) => label === task)));
      for (const [state, hints] of [["cold", cold], ["cachedMail", cached]]) {
        const properties = hints.tools[1].inputSchema.properties;
        assert.ok(properties.task && properties.locale);
        if (state === "cachedMail") assert.deepEqual(properties.topic.enum, ["mail.messages", "mail.folders"]);
        results.push({ grant: current.lineage, locale, state, tasks: await score(fixture, locale, prompts),
          labels: await score(fixture, locale, labels) });
      }
    }
  }
  return results;
}

function cursors() {
  const values = new Map();
  return {
    async put(_owner, value, _expires, recheck) {
      recheck();
      assert.ok(values.size < 128);
      const key = String(values.size).padStart(43, "x");
      values.set(key, value);
      return key;
    },
    async get(_owner, key) { return values.get(key); },
  };
}

async function boundaries() {
  const target = extraReads.find(c => c.operation.op === "meetings.online.find");
  const { right, operation } = target;
  const store = cursors();
  const hidden = grant("limited", readRights);
  const off = grant("limited", readRights, [right]);
  const pending = grant("limited", readRights, [], [right]);
  const call = (current, q) => catalog.discover(current, q, store);
  for (const key of ["topic", "op", "task"]) {
    for (const value of [key === "topic" ? operation.topic : operation.op, "unknown.item"]) {
      await assert.rejects(call(hidden, { [key]: value }), { code: "unavailable" });
    }
  }
  assert.equal(await call(hidden, {}), await discover(hidden, {}, store));
  assert.deepEqual(catalog.topics(off), catalog.topics(hidden));
  for (const locale of ["en", "es", "ja"]) {
    const task = operation.label[locale];
    for (const [current, status] of [[off, "off"], [pending, "admin-pending"]]) {
      const text = await call(current, { task, locale });
      assert.ok(text.includes(task + " " + status));
      assert.ok(!text.includes(operation.signature));
      await assert.rejects(call(current, { op: operation.op }), { code: "unavailable" });
    }
    const enabled = grant("limited", [...readRights, right]);
    assert.ok((await call(enabled, { task, locale })).includes(operation.signature));
  }
  const list = extraReads.find(c => c.operation.op === "meetings.transcripts.list");
  const content = extraReads.find(c => c.operation.op === "meetings.transcripts.content");
  // A downstream selection cannot supply a missing meeting or transcript reference.
  for (const current of [
    grant("limited", [list.right, content.right]),
    grant("limited", [list.right, content.right], [right]),
    grant("limited", [list.right, content.right], [], [right]),
    grant("limited", [right, content.right]),
  ]) {
    assert.ok(!catalog.topics(current).includes(content.operation.topic));
    await assert.rejects(call(current, { op: content.operation.op }), { code: "unavailable" });
    await assert.rejects(call(current, { topic: content.operation.topic }), { code: "unavailable" });
    assert.ok(!(await call(current, {})).includes(content.right.id));
  }
  const complete = grant("limited", [right, list.right, content.right]);
  assert.ok((await call(complete, { op: content.operation.op })).includes(content.operation.signature));
  const summary = await call(expanded.current, { locale: "ja" });
  const cursor = /^cursor (\S+)$/m.exec(summary)?.[1];
  assert.ok(cursor);
  for (const change of [{ generation: 2 }, { lineage: "sibling" }, { rev: "old" }, { policyVersion: "new" }]) {
    await assert.rejects(call({ ...expanded.current, ...change }, { cursor }), { code: "invalid_cursor" });
  }
}

function synthetic() {
  const groups = ["mail", "calendar", "people", "tasks", "teams", "meetings", "files", "excel", "sharepoint", "onenote"];
  // Synthetic copies have new IDs and cannot satisfy the original reference chains.
  const standalone = extraReads.filter(sample => !sample.right.requiresAny);
  const samples = groups.flatMap(group => Array.from({ length: 30 }, (_, i) => {
    const op = group + ".sample" + i;
    const sample = standalone[i % standalone.length];
    const label = { en: "Example " + i, es: "Ejemplo " + i, ja: "長い表示名".repeat(4) + i };
    return discoveryOption({
      right: { ...sample.right, id: op, label: label.en },
      operation: { ...sample.operation, op, right: op, topic: op + ".items", label,
        signature: sample.operation.signature.replace(sample.operation.op, op) },
    });
  }));
  return { directory: createDiscovery(samples), current: grant("synthetic", [...readRights, ...samples.map(s => s.right)]),
    actions: [...reads, ...samples.flatMap(s => s.actions)] };
}

function size(result) {
  const frame = JSON.stringify({ jsonrpc: "2.0", id: 1, result });
  return { bytes: Buffer.byteLength(frame), tokens: encode(frame).length };
}

async function cost(fixture) {
  const { current, directory, actions } = fixture;
  const descriptors = size(await listing(fixture));
  assert.ok(descriptors.bytes < 5000);
  const topics = directory.topics(current);
  const store = cursors();
  const queries = [{}, ...topics.map(topic => ({ topic })), ...actions.map(a => ({ op: a.op }))];
  const metrics = {};
  for (const query of queries) {
    const text = await directory.discover(current, { ...query, locale: "ja" }, store);
    // Fix the variable UUID text without changing byte length.
    const stable = text.replace(/"intentId":"[a-f0-9-]{36}"/g, '"intentId":"12345678-abcd-7000-8000-123456789abc"');
    const frame = size({ resultType: "complete", ...message(stable) });
    const category = query.op ? "detail" : "browse";
    assert.ok(frame.bytes <= (query.op ? 12288 : 4096));
    const stat = metrics[category] ??= { pages: 0, peakBytes: 0, peakTokens: 0 };
    stat.pages++;
    stat.peakBytes = Math.max(stat.peakBytes, frame.bytes);
    stat.peakTokens = Math.max(stat.peakTokens, frame.tokens);
    for (const [, cursor] of text.matchAll(/^cursor (\S+)$/gm)) queries.push({ cursor });
  }
  return { operations: actions.length, topics: topics.length, descriptors, ...metrics };
}

async function registry() {
  const additions = [...extraReads, ...extraChanges];
  // Unsubscribe requires independent removal permission. It has no standalone action.
  const labelsByLocale = Object.fromEntries(["en", "es", "ja"].map(locale =>
    [locale, describeChoice(removalRight, locale).label]));
  const removal = { right: removalRight, labels: labelsByLocale, terms: "", actions: [] };
  const fixture = {
    directory: createWorkloadDiscovery([removal, ...additions.map(discoveryOption)]),
    current: grant("registry", [...rights, removalRight, ...additions.map(entry => entry.right)]),
    actions: [...operations, ...additions.map(entry => entry.operation)],
  };
  const labels = {};
  for (const locale of ["en", "es", "ja"]) {
    labels[locale] = await score(fixture, locale, fixture.actions.map(a => [a.op, a.label[locale]]));
  }
  return { ...await cost(fixture), labels };
}

export async function measureDiscovery() {
  await boundaries();
  const retrieval = await cohorts();
  return {
    scope: "Offline, preselected server and grant. Cached clients reuse the task field. No host selection, approval or Graph execution.",
    wire: "Modeled modern JSON-RPC response bodies, Japanese browse and detail, fixed intent IDs and cursor lengths, o200k_base. No HTTP headers.",
    unscored: ["With Gmail also available, find the receipt in my work Outlook mailbox.",
      "Find the message from Sam when both accounts contain a Sam. Clarify first."],
    baseline, retrieval, passed: retrieval.every(r => r.tasks.pass && r.labels.pass),
    registry: await registry(), compiled: await cost(expanded), synthetic: await cost(synthetic()),
  };
}

if (import.meta.main) {
  const report = await measureDiscovery();
  console.log(JSON.stringify(report, null, 2));
  if (!report.passed) process.exitCode = 1;
}
