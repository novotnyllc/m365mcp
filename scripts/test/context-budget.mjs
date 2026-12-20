import assert from "node:assert/strict";
import { encode } from "gpt-tokenizer/encoding/o200k_base";
import { opaque } from "@m365mcp/broker/src/clients.ts";
import { Keyring } from "@m365mcp/broker/src/state.ts";
import { storage } from "@m365mcp/broker/test/storage.mjs";
import { operations, rights } from "@m365mcp/graph/src/catalog.ts";
import { effects } from "../../apps/m365/src/effects.ts";
import { plan, rights as readRights } from "@m365mcp/graph/src/mail.ts";
import { createDiscovery } from "../../apps/m365/src/discovery.ts";
import { topicSchema } from "../../apps/m365/src/tools.ts";
import { mcp } from "../../apps/m365/src/mcp.ts";

const version = "2026-07-28";
const discover = "microsoft365_discover";
const execute = "microsoft365_execute";
const grants = ["Northwind", "Contoso"].map((tenant, index) => ({
  identity: {
    tid: tenant, oid: "sam", name: "佐藤".repeat(40), nickname: tenant.padEnd(80, "社"),
    email: "山".repeat(60) + "@" + (index ? ("川".repeat(60) + ".").repeat(3) : "川".repeat(60) + ".") + "example",
  },
  lineage: tenant, profileId: "pr_" + tenant.padEnd(43, "a"),
  rev: ["r7Yp9dXqN2f5Bv3kL0mZ8AqEv0Gv3x4VNSaJ1GmWzxQ", "E9tyr6HMsKdUVj2e7Wx6kZGXHF0t4q4gT_urNBhwdR8"][index],
  clientId: "budget", generation: 1, revision: 1, policyVersion: "1",
  rights: index ? readRights : rights,
  eligible: rights.map(right => ({ ...right, status: index && right.effect !== "read" ? "off" : "on" })),
  recheck() {},
  dispatch() { assert.fail("Unexpected workload access"); },
  approvalLink() { return "https://example.test/approve?ticket=" + opaque(); },
}));

function size(text) {
  return { bytes: Buffer.byteLength(text), tokens: encode(text).length };
}

function total(parts) {
  return parts.reduce(({ bytes, tokens }, part) => ({
    bytes: bytes + part.bytes, tokens: tokens + part.tokens,
  }), { bytes: 0, tokens: 0 });
}

function permitted(grant) {
  return operations.filter(action => grant.rights.some(right => right.id === action.right));
}

function session(grant, changes) {
  const reads = [];
  const mail = {
    read(current, op, args) {
      assert.equal(current, grant);
      reads.push(op);
      const { project } = plan(op, args);
      return { complete: true, items: [project({
        id: "message1", conversationId: "conversation1", subject: "November invoice",
        from: { emailAddress: { address: "billing@vendor.example" } },
        receivedDateTime: "2026-11-09T12:00:00Z", isRead: false,
      })] };
    },
  };
  return { reads, ...wireSession(request => mcp(request, grant, mail, {}, changes)) };
}

// Measure raw JSON-RPC bodies, including compatibility text, before parsing.
export function wireSession(send) {
  const frames = [];
  let elapsed = 0;
  async function rpc(method, name, input, error = false) {
    const id = frames.length + 1;
    const params = { _meta: {
      "io.modelcontextprotocol/protocolVersion": version,
      "io.modelcontextprotocol/clientCapabilities": {},
      "io.modelcontextprotocol/clientInfo": { name: "budget", version: "1" },
    }, name, arguments: input };
    const body = JSON.stringify({ jsonrpc: "2.0", id, method, params });
    const request = new Request("https://example.test/mcp", {
      method: "POST", body, headers: {
        Accept: "application/json, text/event-stream", "Content-Type": "application/json",
        "MCP-Protocol-Version": version, "MCP-Method": method, ...(name && { "MCP-Name": name }),
      },
    });
    const start = performance.now();
    const response = await send(request);
    assert.equal(response.status, 200);
    const raw = await response.text();
    elapsed += performance.now() - start;
    const frame = { method: name ?? method, selector: input?.op ?? input?.topic, request: size(body), response: size(raw) };
    frames.push(frame);
    const limit = method === "tools/list" ? 4999 : name === discover ? input.op ? 12288 : 4096 : 32768;
    assert.ok(frame.response.bytes <= limit, JSON.stringify(frame));
    const reply = JSON.parse(raw);
    assert.equal(reply.id, id);
    assert.equal(reply.result.resultType, "complete");
    if (name) assert.equal(reply.result.isError, error, JSON.stringify(frame));
    return reply.result;
  }
  return {
    frames, rpc, elapsedMs: () => elapsed,
    async call(name, args, error) {
      return (await rpc("tools/call", name, args, error)).content[0].text;
    },
  };
}

// Expected operation, English, Spanish, Japanese. Keep independent of catalog hints.
const cases = [
  ["search", "Find an invoice", "Busca la factura", "請求書を探して"],
  ["get", "Open this message", "Abre el mensaje", "メール本文を読んで"],
  ["unread", "Show my unread emails", "Correos sin leer", "未読メールはある？"],
  ["thread", "Show this conversation", "Ver el hilo", "この会話を見せて"],
  ["list", "My latest messages", "Correos recientes", "最新メールを見せて"],
  ["folders", "Show mailbox folders", "Mis carpetas", "フォルダを表示"],
  ["children", "Which subfolders are here?", "Mostrar subcarpetas", "サブフォルダは？"],
  ["folderMessages", "Messages in this folder", "Mensajes de una carpeta", "フォルダ内のメール"],
  ["search", "Search correo", "Buscar invoices", "メールでinvoiceを検索"],
  ["thread", "Email thread", "Ver la conversación", "スレッドを表示"],
];

const changeCases = [
  ["move", "Move this message", "Mover este mensaje", "このメールを移動"],
  ["createDraft", "Compose an email", "Redactar un correo", "メールの下書きを作成"],
  ["createReply", "Reply to this email", "Responder al correo", "メールに返信したい"],
  ["editDraft", "Update my draft", "Editar mi borrador", "下書きを修正"],
  ["send", "Send an email", "Enviar un correo", "新しいメールを送信"],
];

// Keep the earlier underspecified prompts as negative controls. Measure
// them separately from their explicit mail counterparts on the same grants.
async function specificity(grant) {
  const { call, frames, reads } = session(grant);
  const results = [];
  for (const [op, ...ambiguous] of [
    ["createReply", "Reply to this", "Responder al mensaje", "これに返信して"],
    ["send", "Send a message", "Enviar un mensaje", "メッセージを送って"],
    ["send", "Send a new message", "Enviar un mensaje nuevo", "新しいメッセージを送信"],
  ]) {
    const positive = changeCases.find(row => row[0] === op);
    for (const [index, locale] of ["en", "es", "ja"].entries()) {
      const quiet = await call(discover, { task: ambiguous[index], locale });
      assert.doesNotMatch(quiet, /\(|intentId| off\n|admin-pending|reconnect/);
      const explicit = await call(discover, { task: positive[index + 1], locale });
      const target = "mail." + op;
      const enabled = permitted(grant).some(a => a.op === target);
      assert.ok(explicit.split("\n")[1]?.startsWith(target + (enabled ? "(" : " ")), explicit);
      if (!enabled) assert.doesNotMatch(explicit, /intentId|\(/);
      results.push({ tenant: grant.identity.tid, op, locale, enabled, ambiguous: frames.at(-2), explicit: frames.at(-1) });
    }
  }
  assert.deepEqual(reads, []);
  return results;
}

async function score(grant, state, locale, prompts) {
  const { rpc, call, reads } = session(grant);
  if (state === "cold") await rpc("tools/list");
  const misses = [];
  let first = 0;
  for (const [expected, task] of prompts) {
    const answer = await call(discover, { task, locale });
    const [header, ...lines] = answer.split("\n");
    assert.equal(header, "rev " + grant.rev);
    const top = lines.slice(0, 3).map(line => line.split("(")[0]);
    assert.ok(top.every(op => permitted(grant).some(action => action.op === op)));
    if (top[0] === expected) first++;
    if (!top.includes(expected)) misses.push({ task, expected, top });
  }
  assert.deepEqual(reads, []);
  assert.ok(misses.length * 10 <= prompts.length, JSON.stringify({ locale, misses }));
  return { tenant: grant.identity.tid, state, locale, first, hits: prompts.length - misses.length, tasks: prompts.length, misses };
}

export function journey(frames, prompt, answer) {
  const wire = total(frames.flatMap(frame => [frame.request, frame.response]));
  return { frames, wire, throughAnswer: total([wire, size(prompt), size(answer)]) };
}

async function firstAnswer(grant, stale) {
  const { call, reads, frames } = session(grant);
  const args = { op: "mail.search", args: { query: "invoice", limit: 5 } };
  if (stale) {
    const refusal = await call(execute, { ...args, rev: "expired" }, true);
    assert.match(refusal, /Rediscover/);
  }
  const found = await call(discover, { task: "Find invoices" });
  assert.ok(found.includes("\nmail.search("));
  const rev = found.split("\n")[0].slice(4);
  assert.equal(rev, grant.rev);
  assert.deepEqual(reads, []);
  const page = JSON.parse(await call(execute, { rev, ...args }));
  assert.deepEqual(reads, [args.op]);
  assert.equal(page.complete, true);
  assert.equal(page.items.length, 1);
  const answer = page.items[0].subject + " from " + page.items[0].from;
  assert.equal(answer, "November invoice from billing@vendor.example");
  return journey(frames, "Show up to five invoice matches in my " + grant.identity.tid +
    " mailbox. Give me the subject and sender.", answer);
}

async function refusals(grant) {
  const { call, frames, reads } = session(grant);
  const unknown = await call(discover, { op: "unknown.operation" }, true);
  const hidden = await call(discover, { op: "mail.send" }, true);
  assert.equal(hidden, unknown);
  assert.equal(hidden, "unavailable");
  assert.deepEqual(reads, []);
  return journey(frames, "Can you use unknown.operation or mail.send?", "Neither operation is available.");
}

async function crossRevision(grant, sibling) {
  const { call, reads, frames } = session(grant);
  const source = session(sibling);
  const summary = await source.call(discover, {});
  const rev = summary.split("\n")[0].slice(4);
  assert.equal(rev, sibling.rev);
  assert.notEqual(rev, grant.rev);
  const result = await call(execute, { rev, op: "mail.unread", args: { limit: 5 } }, true);
  assert.match(result, /Rediscover/);
  assert.deepEqual([...source.reads, ...reads], []);
  return journey([...source.frames, ...frames], "Can I reuse a discovery revision on another account?",
    "No. Rediscover on the intended account.");
}

async function proposal() {
  const [full, read] = grants;
  const { db, sql } = storage();
  try {
    const keys = new Keyring({
      ISSUER: "https://example.test", ENTRA_CLIENT_ID: "app", BROKER_KEYS: JSON.stringify({ active: "a", keys: { a: opaque() } }),
    }, "https://graph.microsoft.com");
    const changes = effects(sql, keys, {});
    const writer = session(full, changes);
    const reader = session(read, changes);
    const task = "Send a new email";
    const off = await reader.call(discover, { task });
    assert.match(off, /Send new message off/);
    assert.doesNotMatch(off, /intentId|mail\.send\(|approvalUrl/);
    const on = await writer.call(discover, { task });
    assert.ok(on.includes("mail.send("));
    const detail = await writer.call(discover, { op: "mail.send" });
    const example = JSON.parse(detail.split("example ")[1]);
    assert.equal(example.rev, full.rev);
    assert.equal(example.op, "mail.send");
    assert.deepEqual(Object.keys(example).sort(), ["args", "intentId", "op", "rev"]);
    const result = JSON.parse(await writer.call(execute, example));
    assert.equal(result.status, "Proposed");
    assert.ok(result.intentId === example.intentId);
    assert.ok(result.approvalUrl?.startsWith("https://example.test/approve?ticket="));
    const check = { status: result.intentId };
    const own = JSON.parse(await writer.call(execute, check));
    assert.deepEqual(Object.keys(own).sort(), ["intentId", "status"]);
    assert.ok(own.status === "Proposed" && own.intentId === example.intentId);
    const foreign = JSON.parse(await reader.call(execute, check));
    assert.ok(foreign.status === "Unavailable" && !foreign.approvalUrl);
    assert.deepEqual([...writer.reads, ...reader.reads], []);
    return {
      warm: journey(writer.frames, task, "Approval is pending. No message has been sent."),
      off: journey(reader.frames.slice(0, 1), task, "Reconnect Microsoft 365 and select Send new message."),
      foreignStatus: reader.frames[1],
    };
  } finally {
    db.close();
  }
}

// Estimate descriptor and summary growth using the real directory with synthetic additions.
// These options are never installed in the MCP handler.
async function expanded(grant, list, summary) {
  const additions = ["calendar", "people", "tasks", "teams", "meetings", "files", "excel", "sharepoint", "onenote"]
    .map(group => {
      const id = group + ".read";
      return {
        right: { ...rights[0], id }, labels: { ja: "項目".repeat(18) },
        actions: [{ op: id, right: id, effect: "read", topic: group + ".items" }],
      };
    });
  const directory = createDiscovery(additions);
  const all = [...readRights, ...additions.map(option => option.right)];
  const current = { ...grant, rights: all, eligible: all.map(right => ({ ...right, status: "on" })) };
  const descriptors = structuredClone(list);
  const properties = descriptors.tools[1].inputSchema.properties;
  const expandedTopics = [...new Set([...properties.topic.enum, ...directory.topics(current)])];
  properties.topic = topicSchema(expandedTopics);
  assert.deepEqual(properties.topic, { type: "string", minLength: 1, maxLength: 128 });
  const text = await directory.discover(current, { locale: "ja" }, {});
  for (const right of all) assert.ok(text.includes("\n" + right.id + " "));
  const frame = result => size(JSON.stringify({ jsonrpc: "2.0", id: 1, result }));
  const browse = frame({ ...summary, content: [{ type: "text", text }] });
  const listing = frame(descriptors);
  assert.ok(browse.bytes <= 4096 && listing.bytes < 5000);
  return { listing, browse };
}

export async function measure() {
  const startup = [];
  const profiles = [];
  const accounts = [];
  const descriptors = [];
  const retrieval = [];
  const exactLabels = [];
  for (const grant of grants) {
    const { rpc, call, frames, reads } = session(grant);
    await rpc("server/discover");
    const list = await rpc("tools/list");
    assert.deepEqual(list.tools.map(tool => tool.name), ["get_me", discover, execute]);
    for (const tool of list.tools.slice(1)) {
      assert.ok(tool.description.includes(grant.identity.nickname));
      assert.equal(tool.description.includes(grant.identity.email), grant === grants[0]);
    }
    descriptors.push(...list.tools);
    startup.push(...frames.splice(0));
    const profile = await rpc("tools/call", "get_me", {});
    const { name, email, nickname } = grant.identity;
    assert.deepEqual(profile.structuredContent, { id: grant.profileId, name, email, nickname });
    assert.deepEqual(JSON.parse(profile.content[0].text), profile.structuredContent);
    profiles.push(...frames.splice(0));
    const summary = await rpc("tools/call", discover, {});
    for (const right of grant.eligible) {
      const row = summary.content[0].text.split("\n").find(line => line.startsWith(right.id + " "));
      assert.ok(row?.split(" ").includes(right.status), right.id);
    }
    assert.equal(Boolean(list.tools[2].inputSchema.properties.intentId), grant.rights === rights);
    const enabled = permitted(grant);
    assert.deepEqual(list.tools[1].inputSchema.properties.topic.enum, [...new Set(enabled.map(a => a.topic))]);
    for (const locale of ["en", "es", "ja"]) {
      const prompts = enabled.map(action => [action.op, action.label[locale]]);
      exactLabels.push(await score(grant, "warm", locale, prompts));
    }
    for (const topic of list.tools[1].inputSchema.properties.topic.enum) {
      const text = await call(discover, { topic });
      for (const action of enabled.filter(a => a.topic === topic)) assert.ok(text.includes(action.op + "("));
    }
    for (const { op } of enabled) assert.ok((await call(discover, { op })).includes(op + "("));
    assert.deepEqual(reads, []);
    accounts.push({
      tenant: grant.identity.tid, enabled: enabled.length, definitions: size(JSON.stringify(list.tools)), browseAndDetail: frames,
      syntheticTenGroupsReadSummary: await expanded(grant, list, summary),
    });
    for (const state of ["cold", "warm"]) {
      for (const [index, locale] of ["en", "es", "ja"].entries()) {
        const tasks = grant.rights === rights ? [...cases, ...changeCases] : cases;
        const prompts = tasks.map(row => ["mail." + row[0], row[index + 1]]);
        retrieval.push(await score(grant, state, locale, prompts));
      }
    }
  }
  const optionalProfiles = total(profiles.flatMap(frame => [frame.request, frame.response]));
  const journeys = [];
  for (const grant of grants) {
    for (const state of ["cold", "warm", "warm-stale"]) {
      const answer = await firstAnswer(grant, state === "warm-stale");
      const setup = state === "cold" ? total(startup.flatMap(frame => [frame.request, frame.response])) : size("");
      const throughAnswer = total([setup, answer.throughAnswer]);
      journeys.push({ tenant: grant.identity.tid, state, ...answer, throughAnswer,
        withBothProfiles: total([throughAnswer, optionalProfiles]) });
    }
  }
  return {
    scope: "Scripted mail reads and local proposal only. No approval or dispatch. Fresh intent IDs and synthetic tickets vary in token count. Cold loads both grants. Warm omits cached setup. Raw JSON-RPC plus prompt and scripted answer, no HTTP headers or host framing.",
    unmeasured: ["host and competing connector selection", "ambiguous sender resolution", "live Graph", "full catalog", "JS and latency (see weekly-unread.mjs)"],
    encoding: "o200k_base", definitions: size(JSON.stringify(descriptors)), accounts, startup, profiles,
    specificity: (await Promise.all(grants.map(specificity))).flat(),
    metric: "Reply and send positives explicitly specify mail. Ambiguous requests are separate negative controls. First and top-three hits (first, hits) for the expected operation in discovery. Separate scripted prompts and exact catalog labels. Account and execution are preselected. No model or host choice is scored.",
    optionalProfiles, retrieval, exactLabels, journeys, refusal: await refusals(grants[1]), proposal: await proposal(),
    crossRevision: await crossRevision(grants[0], grants[1]),
    unscoredHostCases: [
      { prompt: "Search my Northwind Outlook mailbox for invoices.", competingConnector: "Gmail", expected: "Northwind" },
      { prompt: "Find an invoice from Sam in my mail.", expected: "Clarify mailbox and sender before reading." },
    ],
  };
}

if (import.meta.main) console.log(JSON.stringify(await measure(), null, 2));
