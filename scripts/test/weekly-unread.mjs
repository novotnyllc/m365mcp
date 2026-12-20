import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { fileURLToPath } from "node:url";
import { build } from "esbuild";
import { Miniflare, convertV4MiniflareOptions, Response } from "miniflare";
import { journey, wireSession } from "./context-budget.mjs";

const messages = [13, 14, 15, 20, 21, 12, 14, 19, 20, 23, 16, 17].map((day, index) => ({
  id: "M" + index, conversationId: "thread", from: null, subject: "Mail " + index, isRead: false,
  receivedDateTime: "2026-12-" + day + "T00:00:00Z",
}));

async function setup(offsets) {
  const config = JSON.parse(await readFile(new URL("../../apps/m365/wrangler.jsonc", import.meta.url), "utf8"));
  const { outputFiles } = await build({
    entryPoints: [fileURLToPath(new URL("./weekly-worker.mjs", import.meta.url))],
    write: false, bundle: true, format: "esm", external: ["node:*", "cloudflare:*"],
  });
  return new Miniflare(convertV4MiniflareOptions({
    cf: false, host: "127.0.0.1", workers: [{
      name: "weekly", modules: true, script: outputFiles[0].text,
      compatibilityDate: config.compatibility_date, compatibilityFlags: config.compatibility_flags,
      workerLoaders: { LOADER: {} }, durableObjects: { DO: { className: "Authority", useSQLite: true } },
      bindings: { PROGRAMS_VERIFIED: "true", PROGRAMS_MONTHLY_LIMIT: "100" },
      outboundService(request) {
        const url = new URL(request.url);
        const offset = Number(url.searchParams.get("$skip"));
        offsets.push(offset);
        if (request.method !== "GET" || url.origin + url.pathname !== "https://graph.microsoft.com/v1.0/me/messages" ||
            url.searchParams.get("$filter") !== "isRead eq false" || url.searchParams.get("$top") !== "5" ||
            ![0, 5, 10].includes(offset)) return new Response(null, { status: 403 });
        url.searchParams.set("$skip", String(offset + 5));
        return Response.json({ value: messages.slice(offset, offset + 5),
          ...(offset + 5 < messages.length && { "@odata.nextLink": url.href }) });
      },
    }],
  }));
}

async function run(runtime, offsets, guest, partial) {
  offsets.length = 0;
  const client = wireSession(async request => runtime.dispatchFetch(request.url, {
    method: request.method, headers: Object.fromEntries(request.headers), body: await request.text(),
  }));
  await client.rpc("server/discover");
  const list = await client.rpc("tools/list");
  assert.ok(list.tools[2].inputSchema.properties.code);
  const op = "mail.unread";
  const detail = await client.call("microsoft365_discover", { op });
  assert.ok(detail.includes('read(op:"mail.unread"'));
  const rev = detail.split("\n")[0].slice(4);
  const execute = async input => JSON.parse(await client.call("microsoft365_execute", { rev, ...input }));
  let count = 0;
  let complete;
  if (guest) {
    const code = `let cursor, n = 0, pages = 0;
do {
  const page = await read("mail.unread", {limit:5}, cursor);
  n += page.items.filter(m => m.receivedDateTime >= "2026-12-14" && m.receivedDateTime < "2026-12-21").length;
  cursor = page.cursor;
  pages++;
} while (cursor${partial ? " && pages < 2" : ""});
return {data:n};`;
    const result = await execute({ code, reads: [op] });
    count = result.data;
    complete = result.coverage.complete;
    assert.equal(result.coverage.calls, offsets.length);
  } else {
    let cursor;
    do {
      const page = await execute({ op, args: { limit: 5 }, cursor });
      count += page.items.filter(item => {
        const time = Date.parse(item.receivedDateTime);
        return time >= Date.UTC(2026, 11, 14) && time < Date.UTC(2026, 11, 21);
      }).length;
      complete = page.complete;
      cursor = page.cursor;
    } while (cursor && (!partial || offsets.length < 2));
  }
  assert.deepEqual(offsets, partial ? [0, 5] : [0, 5, 10]);
  assert.equal(count, partial ? 6 : 8);
  assert.equal(complete, !partial);
  const prompt = "Count unread messages received December 14–20, 2026 UTC." + (partial ? " Stop after two pages." : "");
  const answer = complete ? count + " unread messages." : count + " matches in two pages. Coverage is incomplete.";
  return { count, complete, providerCalls: offsets.length, elapsed: client.elapsedMs(), ...journey(client.frames, prompt, answer) };
}

export async function compare(timing = false) {
  const offsets = [];
  const runtime = await setup(offsets);
  try {
    const results = {};
    for (const partial of [false, true]) {
      const pair = {};
      const samples = { direct: [], program: [] };
      for (let i = 0; i <= (timing ? 20 : 0); i++) {
        for (const path of i % 2 ? ["program", "direct"] : ["direct", "program"]) {
          const { elapsed, ...result } = await run(runtime, offsets, path === "program", partial);
          if (!i) pair[path] = result;
          else {
            assert.deepEqual(result, pair[path]);
            samples[path].push(elapsed);
          }
        }
      }
      if (timing) for (const [path, times] of Object.entries(samples)) {
        times.sort((a, b) => a - b);
        pair[path].milliseconds = { samples: times.length, p50: times[9], p95: times[18] };
      }
      assert.ok(pair.program.throughAnswer.tokens < pair.direct.throughAnswer.tokens);
      results[partial ? "partial" : "full"] = pair;
    }
    return results;
  } finally {
    await runtime.dispose();
  }
}

if (import.meta.main) console.log(JSON.stringify({
  scope: "Local workerd, synthetic provider. o200k_base over JSON-RPC, prompt and scripted answer. Warm runtime, fresh guest. Sum of HTTP round trips through body reads, excluding tokenization. One warmup then 20 alternating paired trials per scenario.",
  ...await compare(true),
}, null, 2));
