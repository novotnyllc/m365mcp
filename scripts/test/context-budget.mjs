import assert from "node:assert/strict";
import { encode } from "gpt-tokenizer/encoding/o200k_base";
import { operations, plan, rights } from "@m365mcp/graph/src/mail.ts";
import { createDiscovery } from "../../apps/m365/src/discovery.ts";
import { mcp } from "../../apps/m365/src/mcp.ts";

const version = "2026-07-28";
const discover = "microsoft365_discover";
const execute = "microsoft365_execute";
const grants = ["Northwind", "Contoso"].map((tenant, index) => ({
  identity: {
    tid: tenant, oid: "sam", name: "佐藤".repeat(40), nickname: tenant.padEnd(80, "社"),
    email: "山".repeat(60) + "@" + ("川".repeat(60) + ".").repeat(3) + "example",
  },
  lineage: tenant, profileId: "pr_" + tenant.padEnd(43, "a"),
  rev: ["r7Yp9dXqN2f5Bv3kL0mZ8AqEv0Gv3x4VNSaJ1GmWzxQ", "E9tyr6HMsKdUVj2e7Wx6kZGXHF0t4q4gT_urNBhwdR8"][index],
  rights, eligible: [{ ...rights[0], status: "on" }], recheck() {},
}));

function size(text) {
  return { bytes: Buffer.byteLength(text), tokens: encode(text).length };
}

function total(parts) {
  return parts.reduce(({ bytes, tokens }, part) => ({
    bytes: bytes + part.bytes, tokens: tokens + part.tokens,
  }), { bytes: 0, tokens: 0 });
}

// Measure raw JSON-RPC bodies, including compatibility text, before parsing.
function session(grant) {
  const frames = [];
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
    const response = await mcp(request, grant, mail, {});
    assert.equal(response.status, 200);
    const raw = await response.text();
    const frame = { method: name ?? method, selector: input?.op ?? input?.topic, request: size(body), response: size(raw) };
    frames.push(frame);
    const limit = method === "tools/list" ? 4999 : name === discover ? input.op ? 12288 : 4096 : 32768;
    assert.ok(frame.response.bytes <= limit, JSON.stringify(frame));
    const reply = JSON.parse(raw);
    assert.equal(reply.id, id);
    assert.equal(reply.result.resultType, "complete");
    if (name) assert.equal(reply.result.isError, error, raw);
    return reply.result;
  }
  return {
    frames, reads, rpc,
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
    assert.ok(top.every(op => operations.some(action => action.op === op)));
    if (top[0] === expected) first++;
    if (!top.includes(expected)) misses.push({ task, expected, top });
  }
  assert.deepEqual(reads, []);
  assert.ok(misses.length * 10 <= prompts.length, JSON.stringify({ locale, misses }));
  return { tenant: grant.identity.tid, state, locale, first, hits: prompts.length - misses.length, tasks: prompts.length, misses };
}

function journey(frames, prompt, answer) {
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

// Estimate descriptor and summary growth using the real directory with synthetic additions.
// These options are never installed in the MCP handler.
async function expanded(grant, list, summary) {
  const additions = ["calendar", "people", "tasks", "teams", "meetings", "files", "excel", "sharepoint", "onenote"]
    .map(group => {
      const id = group + ".read";
      return {
        right: { ...rights[0], id }, labels: { ja: "項目".repeat(18) },
        actions: [{ topic: group + ".items" }],
      };
    });
  const directory = createDiscovery(additions);
  const all = [...rights, ...additions.map(option => option.right)];
  const current = { ...grant, rights: all, eligible: all.map(right => ({ ...right, status: "on" })) };
  const descriptors = structuredClone(list);
  descriptors.tools[1].inputSchema.properties.topic.enum = directory.topics(current);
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
  for (const grant of grants) {
    const { rpc, call, frames, reads } = session(grant);
    await rpc("server/discover");
    const list = await rpc("tools/list");
    assert.deepEqual(list.tools.map(tool => tool.name), ["get_me", discover, execute]);
    descriptors.push(...list.tools);
    startup.push(...frames.splice(0));
    const profile = await rpc("tools/call", "get_me", {});
    const { name, email, nickname } = grant.identity;
    assert.deepEqual(profile.structuredContent, { id: grant.profileId, name, email, nickname });
    assert.deepEqual(JSON.parse(profile.content[0].text), profile.structuredContent);
    profiles.push(...frames.splice(0));
    const summary = await rpc("tools/call", discover, {});
    assert.match(summary.content[0].text, /mail.read/);
    for (const topic of list.tools[1].inputSchema.properties.topic.enum) {
      const text = await call(discover, { topic });
      for (const action of operations.filter(a => a.topic === topic)) assert.ok(text.includes(action.op + "("));
    }
    for (const { op } of operations) assert.ok((await call(discover, { op })).includes(op + "("));
    assert.deepEqual(reads, []);
    accounts.push({
      tenant: grant.identity.tid, definitions: size(JSON.stringify(list.tools)), browseAndDetail: frames,
      syntheticTenGroups: await expanded(grant, list, summary),
    });
    for (const state of ["cold", "warm"]) {
      for (const [index, locale] of ["en", "es", "ja"].entries()) {
        const prompts = cases.map(row => ["mail." + row[0], row[index + 1]]);
        retrieval.push(await score(grant, state, locale, prompts));
      }
    }
  }
  const exactLabels = [];
  for (const locale of ["en", "es", "ja"]) {
    const prompts = operations.map(action => [action.op, action.label[locale]]);
    exactLabels.push(await score(grants[0], "warm", locale, prompts));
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
    scope: "Scripted mail reads. Cold loads both grants. Warm omits cached setup. Raw JSON-RPC plus prompt and scripted answer, no HTTP headers or host framing.",
    unmeasured: ["host and competing connector selection", "ambiguous sender resolution", "live Graph", "full catalog", "JS and latency"],
    encoding: "o200k_base", definitions: size(JSON.stringify(descriptors)), accounts, startup, profiles,
    metric: "First and top-three hits (first, hits) for the expected operation in discovery. Separate scripted prompts and exact catalog labels. Account and execution are preselected. No model or host choice is scored.",
    optionalProfiles, retrieval, exactLabels, journeys, refusal: await refusals(grants[0]),
    crossRevision: await crossRevision(grants[0], grants[1]),
    unscoredHostCases: [
      { prompt: "Search my Northwind Outlook mailbox for invoices.", competingConnector: "Gmail", expected: "Northwind" },
      { prompt: "Find an invoice from Sam in my mail.", expected: "Clarify mailbox and sender before reading." },
    ],
  };
}

if (import.meta.main) console.log(JSON.stringify(await measure(), null, 2));
