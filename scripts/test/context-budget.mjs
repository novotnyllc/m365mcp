// Supply the two-listener capture from pinned-upstream.mjs. Never use a live tenant.
import { compact, tools } from "../../sidecar/src/http/compact.ts";
import { revision, operationFor } from "../../sidecar/src/catalog.ts";
import { parseConfig } from "../../sidecar/src/config.ts";
import { env } from "../../sidecar/test/fixtures.ts";
import { directResult } from "../../sidecar/src/listener.ts";
import manifest from "../../infra/m365-effects.json" with { type: "json" };
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { gzipSync } from "node:zlib";
import { encode } from "gpt-tokenizer/encoding/o200k_base";

export function measure(value) {
  const json = JSON.stringify(value);
  return { bytes: Buffer.byteLength(json), gzip: gzipSync(json).length, tokens: encode(json).length };
}

export function baseline(full, reads) {
  const { groups } = JSON.parse(readFileSync(new URL("../../infra/m365-permissions.json", import.meta.url)));
  const profiles = {
    full: [379, full, () => true, true],
    read: [191, reads, () => true, false],
    standardRead: [185, reads, (g) => !g.requiresAll, false],
    standardWrite: [367, full, (g) => !g.requiresAll, true],
    mail: [12, reads, (g) => g.id === "mail", false],
    mailCalendarWrite: [45, full, (g) => ["mail", "calendars"].includes(g.id), "calendars"],
  };
  const report = {};
  for (const [id, [expected, tools, include, write]] of Object.entries(profiles)) {
    const names = groups
      .filter(include)
      .flatMap((g) => [
        ...(g.read?.tools ?? []),
        ...(write === true || write === g.id ? (g.write?.tools ?? []) : []),
      ])
      .sort();
    const visible = tools.filter((t) => names.includes(t.name));
    assert.deepEqual(visible.map((t) => t.name).sort(), names);
    assert.equal(visible.length, expected);
    report[id] = { count: expected, ...measure(visible) };
  }
  return report;
}

// Capture the broker's complete RPC, including both representations of
// every result. Supply synthetic listener and guest results only.
const names = Object.keys(manifest.operations);
const available = names.filter((name) => operationFor(names, name));
const config = { ...parseConfig(env), ANALYSIS_PAUSED: false };
const bytes = (value) => Buffer.byteLength(JSON.stringify(value));
function guard(definitions) {
  assert.deepEqual(
    definitions.map((d) => d.name).sort(),
    ["analyze", "discover", "read", "write"],
  );
  assert(bytes(definitions) < 5000);
}
function protocol(modern) {
  const clientInfo = { name: "fixture", version: "1" };
  const session = { pk: "fixture", preset: "p2.fixture" };
  return async (method, params = {}, answer, id = 1) => {
    const headers = {};
    const version = "2026-07-28";
    if (modern) {
      headers["mcp-method"] = method;
      headers["mcp-protocol-version"] = version;
      if (params.name) headers["mcp-name"] = params.name;
      params = {
        ...params,
        _meta: {
          "io.modelcontextprotocol/protocolVersion": version,
          "io.modelcontextprotocol/clientInfo": clientInfo,
          "io.modelcontextprotocol/clientCapabilities": {},
        },
      };
    } else if (method === "initialize")
      params = { protocolVersion: "2025-11-25", clientInfo, capabilities: {} };
    const request = { jsonrpc: "2.0", id, method, params };
    let response;
    const out = {
      writeHead(status) {
        assert.equal(status, 200);
      },
      end(body) {
        response = JSON.parse(body);
      },
    };
    await compact({ headers, headersDistinct: {} }, out, config, session, names, request, async () => answer);
    assert(response.result, JSON.stringify(response.error));
    if (method === "tools/call")
      assert.deepEqual(JSON.parse(response.result.content[0].text), response.result.structuredContent);
    return [request, response];
  };
}

async function report(modern) {
  const rpc = protocol(modern);
  const boot = [...(await rpc(modern ? "server/discover" : "initialize")), ...(await rpc("tools/list"))];
  guard(boot.at(-1).result.tools);
  assert(bytes(boot) < 6000);
  const search = (args, id) => rpc("tools/call", { name: "discover", arguments: args }, undefined, id);
  const execute = (name, args, answer) => rpc("tools/call", { name, arguments: args }, answer);
  let maxSearch = 0,
    maxSchema = 0,
    pages = 0,
    schemas = 0;
  const found = [];
  async function browse(filters) {
    const [, response] = await search(filters, "\u0001".repeat(96));
    maxSearch = Math.max(maxSearch, bytes(response));
    pages++;
    return response.result.structuredContent;
  }
  const overview = await browse({});
  for (const { family } of overview.families) {
    for (const { area } of (await browse({ family })).areas) {
      let cursor;
      do {
        const page = await browse({ area, cursor });
        found.push(...page.items.map((item) => item.operation));
        cursor = page.nextCursor;
      } while (cursor);
    }
  }
  for (const operation of available) {
    const [, response] = await search({ operation }, "\u0001".repeat(96));
    assert.equal(response.result.structuredContent.operation, operation);
    maxSchema = Math.max(maxSchema, bytes(response));
    schemas++;
  }
  assert.deepEqual(found.sort(), available.toSorted());
  assert(maxSchema <= 12288 && maxSearch <= 4096);
  const days = Array.from({ length: 7 }, (_, i) => "2026-01-0" + (i + 1));
  const reads = [
    { operation: "list-mail-messages", arguments: {} },
    { operation: "get-calendar-view", arguments: {} },
  ];
  const discovery = [];
  const direct = [];
  for (const [i, { operation }] of reads.entries()) {
    const lookup = await search({ query: i ? "upcoming meetings" : "unread mail" });
    assert(lookup[1].result.structuredContent.items.some((item) => item.operation === operation));
    discovery.push(...lookup, ...(await search({ operation })));
    const args = i
      ? { top: 35, startDateTime: days[0] + "T00:00:00Z", endDateTime: "2026-01-08T00:00:00Z" }
      : { top: 35 };
    operationFor(names, operation).args.parse(args);
    const value = Array.from({ length: 35 }, (_, n) => {
      const day = days[n % 7],
        subject = "Synthetic item " + n;
      return i
        ? { subject, start: { dateTime: day + "T10:00:00", timeZone: "UTC" }, isCancelled: false }
        : { subject, receivedDateTime: day + "T11:00:00Z", isRead: false };
    });
    direct.push(
      ...(await execute(
        "read", { revision, operation, arguments: args },
        { data: directResult(operation, { value }), more: false },
      )),
    );
  }
  const program = `function analyze({input1,input2}) {
    return {rows:[...new Set(input1.map(m=>m.day))].sort().map(day=>({
      day, unread:input1.filter(m=>m.day===day&&!m.isRead).length,
      meetings:input2.filter(e=>e.day===day&&!e.isCancelled).length
    }))};
  }`;
  const guest = await execute(
    "analyze", {
      shape: "daily-v1",
      revision,
      from: days[0],
      days: 7,
      program,
      reads,
      requestId: "synthetic-week-1",
    },
    {
      rows: days.map((day) => ({ day, unread: 5, meetings: 5 })),
      from: days[0],
      days: 7,
      truncated: false,
      coverage: reads.map((_, n) => ({
        alias: "input" + (n + 1),
        rows: 35,
        more: false,
        fetchedAt: "2026-01-08T00:00:00.000Z",
      })),
    },
  );
  const cold = [...boot, ...discovery];
  const results = {
    bootstrap: measure(boot),
    directCold: measure([...cold, ...direct]),
    analysisCold: measure([...cold, ...guest]),
    directWarm: measure(direct),
    analysisWarm: measure(guest),
  };
  assert(results.analysisCold.tokens < results.directCold.tokens);
  console.log({ modern, pages, schemas, maxSearch, maxSchema });
  console.table(results);
}

if (import.meta.main) {
  guard(tools);
  assert.throws(() => guard([{ ...tools[0], description: "x".repeat(5000) }, ...tools.slice(1)]));
  assert.equal(available.length, 170);
  console.log({ tools: measure(tools) });
  for (const modern of [false, true]) await report(modern);
  if (process.argv[2]) console.table(baseline(...JSON.parse(readFileSync(process.argv[2]))));
}
