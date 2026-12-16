// Runs inside the immutable upstream image with --network none and an empty writable tmpfs.
// For local verification pass an absolute path to the extracted image's dist/index.js.
import { createHash } from "node:crypto";
import { writeFileSync } from "node:fs";
import assert from "node:assert/strict";
import { spawn, execFileSync } from "node:child_process";
import { once } from "node:events";
import { mkdtempSync, readFileSync, readdirSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { setTimeout as sleep } from "node:timers/promises";

const entry = process.argv[2] ?? "/usr/local/lib/node_modules/@softeria/ms-365-mcp-server/dist/index.js";
// Match the daily-v1 snapshot arguments in dispatch.ts and check the actual
// Graph request as well as the response shape consumed by the broker.
const startDateTime = "2026-01-01T00:00:00Z";
const endDateTime = "2026-01-08T00:00:00.000Z";
const filter = "receivedDateTime ge " + startDateTime + " and receivedDateTime lt " + endDateTime;
const select = "id,subject,from,sender,receivedDateTime,isRead,hasAttachments,bodyPreview";
const reads = [
  ...[
    ["list-mail-messages", "/me/messages", {}],
    ["list-mail-folder-messages", "/me/mailFolders/inbox/messages", { mailFolderId: "inbox" }],
    ["list-mail-folder-messages-delta", "/me/mailFolders/inbox/messages/delta()", { mailFolderId: "inbox" }],
    ["list-shared-mailbox-messages", "/users/shared/messages", { userId: "shared" }],
    ["list-shared-mailbox-folder-messages", "/users/shared/mailFolders/inbox/messages", { userId: "shared", mailFolderId: "inbox" }],
  ].map(([name, path, args]) => ({
    name,
    args: { ...args, top: 5, select },
    path: "/v1.0" + path,
    query: { $top: "5", $select: select },
    result: { value: [{ id: "message", subject: "Budget", bodyPreview: "Summary", isRead: false }] },
  })),
  ...[0, 10].map(from => ({
    name: "search-files",
    path: "/v1.0/search/query",
    args: { queryString: "budget", ...(from && { from }) },
    body: { requests: [{ entityTypes: ["driveItem"], query: { queryString: "budget" }, from, size: 10 }] },
    result: { value: [{ hitsContainers: [{ hits: [{ resource: { id: "file" } }], total: 11, moreResultsAvailable: !from }] }] },
  })),
  {
    name: "list-mail-messages",
    args: { top: 100, select: "receivedDateTime,isRead", filter },
    path: "/v1.0/me/messages",
    query: { $top: "100", $select: "receivedDateTime,isRead", $filter: filter },
    result: { value: [{ receivedDateTime: "2026-01-02T11:30:00Z", isRead: true }] },
  },
  {
    name: "get-calendar-view",
    args: { top: 100, select: "start,isCancelled", startDateTime, endDateTime, timezone: "UTC" },
    path: "/v1.0/me/calendarView",
    query: { $top: "100", $select: "start,isCancelled", startDateTime, endDateTime },
    result: { value: [{ start: { dateTime: "2026-01-03T09:30:00.0000000", timeZone: "UTC" }, isCancelled: false }] },
  },
  {
    name: "get-excel-range-format",
    args: { driveId: "drive", driveItemId: "item", workbookWorksheetId: "{00000000-0000-0000-0000-000000000000}", address: "A1:B2" },
    path: "/v1.0/drives/drive/items/item/workbook/worksheets/{00000000-0000-0000-0000-000000000000}/range(address='A1:B2')/format",
    result: { columnWidth: 12.5, rowHeight: 15, horizontalAlignment: "Left", verticalAlignment: "Top", wrapText: false },
  },
  {
    name: "list-onenote-pages",
    args: { top: 10 },
    path: "/v1.0/me/onenote/pages",
    result: { value: [{ id: "page", title: "Notes", createdDateTime: startDateTime }] },
  },
  {
    name: "get-meeting-transcript",
    args: { onlineMeetingId: "meeting", callTranscriptId: "transcript" },
    path: "/v1.0/me/onlineMeetings/meeting/transcripts/transcript",
    result: { id: "transcript", createdDateTime: startDateTime, meetingId: "meeting" },
  },
  {
    name: "list-meeting-recordings",
    args: { onlineMeetingId: "meeting", top: 10 },
    path: "/v1.0/me/onlineMeetings/meeting/recordings",
    result: { value: [{ id: "recording", createdDateTime: startDateTime, meetingId: "meeting" }] },
  },
];
// No outbound connection is needed for discovery, listing, or rejecting unavailable tools.
// Block outbound sockets even when testing the extracted package outside Docker.
const guard = "data:text/javascript," + encodeURIComponent(
  `import { Socket } from "node:net";
   import { isDeepStrictEqual } from "node:util";
   Socket.prototype.connect = () => process.exit(93);
   const seen = new Set();
   const reads = ${JSON.stringify(reads)};
   globalThis.fetch = async (input, init) => {
     const url = new URL(input);
     const fail = () => process.exit(93);
     if (url.origin !== "https://graph.microsoft.com") fail();
     const read = reads.find(r => {
       if (r.path !== decodeURIComponent(url.pathname)) return false;
       if (r.body) return init.method === "POST" && isDeepStrictEqual(r.body, JSON.parse(init.body));
       if (init.method !== "GET") return false;
       return !r.query || (url.searchParams.size === Object.keys(r.query).length &&
         Object.entries(r.query).every(([key, value]) => url.searchParams.get(key) === value));
     });
     const key = read ?? url.pathname + (url.pathname.endsWith("/sendMail") ? JSON.parse(init.body).Message.subject : "");
     if (seen.has(key)) fail();
     seen.add(key);
     if (read) {
       if (read.args.timezone && !new Headers(init.headers).get("Prefer")?.includes('outlook.timezone="UTC"')) fail();
       return Response.json(read.result);
     }
     if (url.pathname === "/v1.0/me/sendMail" && init.method === "POST") {
       const body = JSON.parse(init.body);
       if (body.Message?.subject==="acceptedCanary") return new Response(null,{status:202});
       if (body.Message?.subject !== "subjectCanary") fail();
       return Response.json({error:{code:"TooManyRequests",message:"Slow down"}},{status:429});
     }
     if (["/v1.0/me/calendars","/v1.0/me/todo/lists"].includes(url.pathname) && init.method === "POST")
       return Response.json({id:"synthetic"},{status:201});
     fail();
   };`,
);
const query = "?code=codeCanary&state=stateCanary&t=ticketCanary";
const checkLogs = text => {
  if (/Canary|[?&](code|state|t)=|@example\.invalid/i.test(text)) throw Error("Upstream log disclosure");
};

// Check the reviewed inventory against both real HTTP surfaces. The permission reports
// alone miss new tools that reuse an existing permission and tools with no static scope.
function checkCatalog(policy, listeners) {
  const { groups, supersedes } = policy;
  const reads = groups.flatMap(group => group.read?.tools ?? []).sort();
  for (const { readOnly, tools, scopes } of listeners) {
    const levels = groups.flatMap(group => [group.read, !readOnly && group.write].filter(Boolean));
    assert.deepEqual(tools.map(tool => tool.name).sort(), levels.flatMap(level => level.tools).sort());
    assert.deepEqual(tools.filter(tool => tool.annotations?.readOnlyHint).map(tool => tool.name).sort(), reads);
    const requested = new Set(levels.flatMap(level => level.scopes));
    for (const [wider, narrower] of Object.entries(supersedes)) {
      if (requested.has(wider)) requested.delete(narrower);
    }
    assert.deepEqual([...requested].sort(), scopes.toSorted());
  }

  // Upstream requests the first alternative for each endpoint and folds narrower
  // scopes away. These three names have no separate entry in the reviewed lock.
  const replacements = new Map([
    ["Files.Read", "Files.Read.All"], ["Tasks.Read", "Tasks.ReadWrite"], ["Chat.ReadBasic", "Chat.Read"],
  ]);
  const endpoints = JSON.parse(readFileSync(join(dirname(entry), "endpoints.json"), "utf8"));
  const byTool = new Map(endpoints.map(endpoint => {
    const scopes = endpoint.scopes ?? endpoint.workScopes;
    // The fixed driveItem search accepts either scope. Use the Files alternative
    // already needed by the drive tools so file search adds no Sites permission.
    if (endpoint.toolName === "search-files") {
      assert.deepEqual(scopes, [["Sites.Read.All"], ["Files.Read.All"]]);
      return [endpoint.toolName, ["Files.Read.All"]];
    }
    const primary = Array.isArray(scopes[0]) ? scopes[0] : scopes;
    return [endpoint.toolName, primary.map(scope => replacements.get(scope) ?? scope)];
  }));
  // HTTP utilities are implemented in code, outside endpoints.json.
  byTool.set("read-mail-text", ["Mail.Read"]);
  byTool.set("parse-teams-url", []);
  for (const group of groups) {
    if (group.requiresAll) continue;
    const covered = new Set();
    for (const level of [group.read, group.write].filter(Boolean)) {
      const needed = new Set();
      for (const name of level.tools) {
        const required = byTool.get(name);
        assert(required?.length || name === "parse-teams-url", `Unscoped tool in ${group.id}: ${name}`);
        for (const scope of required) if (!covered.has(scope)) needed.add(scope);
      }
      assert.deepEqual(level.scopes.toSorted(), [...needed].sort(), group.id);
      for (const scope of needed) covered.add(scope);
    }
  }
  // Only the fixed, drive-item variant of Microsoft Search belongs in Files.
  const search = endpoints.find(endpoint => endpoint.toolName === "search-files");
  assert.deepEqual(search.fixedBody?.requests.map(request => request.entityTypes), [["driveItem"]]);
  const targets = Object.entries(search.bodyParams).map(([key, field]) => [key, field.target]);
  assert.deepEqual(Object.fromEntries(targets), {
    queryString: ["requests", 0, "query", "queryString"],
    size: ["requests", 0, "size"], from: ["requests", 0, "from"], fields: ["requests", 0, "fields"],
  });
}

async function test(readOnly) {
  const n = Number(readOnly);
  const root = mkdtempSync(join(tmpdir(), "listener-"));
  const env = {
    HOME: root, MS365_MCP_LOG_DIR: join(root, "logs"), NODE_ENV: "production",
    MS365_MCP_GRAPH_MAX_RETRIES: "0", MS365_MCP_AUDIT_LOG: "false",
    LOG_LEVEL: "error", MS365_MCP_REDACT_PII: "true", MS365_MCP_DISABLE_CIMD: "true",
    MS365_MCP_DISABLE_DCR: "true", MS365_MCP_TRUST_PROXY_HOPS: "0",
    MS365_MCP_ATTACHMENT_URL_BASE: "https://mcp.example.invalid",
  };
  const base = ["--import", guard, entry, "--org-mode", ...(readOnly ? ["--read-only"] : [])];
  const origin = "http://127.0.0.1:300" + n;
  const downloads = "http://127.0.0.1:310" + n;
  const args = [...base, "--http", "127.0.0.1:300" + n,
    "--attachment-host", "127.0.0.1", "--attachment-port", "310" + n, "--enable-attachment-urls"];
  const child = spawn(process.execPath, args, { cwd: root, env, stdio: ["ignore", "pipe", "pipe"] });
  const closed = once(child, "close");
  let logs = "";
  for (const stream of [child.stdout, child.stderr]) {
    stream.on("data", bytes => {
      logs += bytes;
      if (logs.length > 1024 * 1024) child.kill("SIGKILL");
    });
  }
  const request = (url, options) => fetch(url, { ...options, redirect: "error", signal: AbortSignal.timeout(5000) });
  let calls = 0;
  let scopes;
  async function rpc(method, params, auth = "Bearer tokenCanary") {
    calls++;
    return request(origin + "/mcp" + query, {
      method: "POST",
      headers: { Authorization: auth, "Content-Type": "application/json", Accept: "application/json, text/event-stream" },
      body: JSON.stringify({ jsonrpc: "2.0", id: calls, method, params }),
    });
  }
  try {
    for (let attempt = 0; ; attempt++) {
      assert(child.exitCode === null && attempt < 150, "Upstream failed to start");
      const response = await request(origin + "/.well-known/oauth-authorization-server").catch(() => null);
      if (response) {
        assert.equal(response.status, 200);
        const metadata = await response.json();
        const report = JSON.parse(execFileSync(process.execPath, [...base, "--list-permissions"], {
          cwd: root, env, encoding: "utf8", timeout: 20_000, stdio: "pipe",
        }));
        scopes = metadata.scopes_supported;
        assert.deepEqual(metadata.scopes_supported.toSorted(), report.permissions.toSorted());
        break;
      }
      await sleep(200);
    }

    // Exercise a local validation error that writes Winston logs without a token exchange.
    const invalid = await request(origin + "/token" + query, {
      method: "POST",
      headers: { Authorization: "Bearer tokenCanary", "Content-Type": "application/json" },
      body: JSON.stringify({ code: "codeCanary", state: "stateCanary", login_hint: "testCanary@example.invalid" }),
    });
    assert.equal(invalid.status, 400);
    await invalid.text();
    const version = "2026-07-28";
    const discover = await request(origin + "/mcp", {
      method: "POST",
      headers: {
        Authorization: "Bearer tokenCanary", "Content-Type": "application/json",
        Accept: "application/json, text/event-stream", "Mcp-Protocol-Version": version, "Mcp-Method": "server/discover",
      },
      body: JSON.stringify({
        jsonrpc: "2.0", id: ++calls, method: "server/discover",
        params: { _meta: {
          "io.modelcontextprotocol/protocolVersion": version,
          "io.modelcontextprotocol/clientInfo": { name: "check", version: "1" },
          "io.modelcontextprotocol/clientCapabilities": {},
        } },
      }),
    });
    assert.equal(discover.status, 200);
    const discovery = await discover.json();
    assert.equal(discovery.id, calls);
    const info = discovery.result;
    assert.deepEqual(Object.keys(info).sort(), [
      "_meta", "cacheScope", "capabilities", "instructions", "resultType", "supportedVersions", "ttlMs",
    ]);
    assert.deepEqual(info.supportedVersions, [version]);
    assert.deepEqual(info.capabilities, { tools: { listChanged: false } });
    assert.deepEqual(Object.keys(info._meta), ["io.modelcontextprotocol/serverInfo"]);
    assert.equal(info.resultType, "complete");
    assert.equal(info.cacheScope, "private");
    assert.equal(info.ttlMs, 0);
    const initialized = await rpc("initialize", {
      protocolVersion: "2025-11-25", capabilities: {}, clientInfo: { name: "check", version: "1" },
    });
    assert.equal(initialized.status, 200);
    const hello = await initialized.json();
    assert.deepEqual(hello.result.capabilities, { tools: { listChanged: false } });
    assert.deepEqual(info._meta["io.modelcontextprotocol/serverInfo"], hello.result.serverInfo);
    assert.equal(info.instructions, hello.result.instructions);
    const listed = await rpc("tools/list", {});
    assert.equal(listed.status, 200);
    const payload = await listed.bytes();
    assert(payload.length <= 4 * 1024 * 1024, "Tool list exceeds the sidecar response budget");
    const { result } = JSON.parse(Buffer.from(payload).toString("utf8"));
    assert.equal(result.nextCursor, undefined);
    const names = result.tools.map(tool => tool.name);
    assert.equal(names.length, new Set(names).size);
    assert.equal(names.length, readOnly ? 191 : 379);
    assert.equal(hello.jsonrpc, "2.0");
    assert(names.includes("list-mail-messages"));
    assert.equal(names.includes("send-mail"), !readOnly);
    const auth = "Bearer e30." + Buffer.from(JSON.stringify({upn:"testCanary@example.invalid"})).toString("base64url") + ".synthetic";
    const operations = [
      ...reads.map(({ name, args, result }) => [name, args, 200, result]),
      ...readOnly ? [] : [
        ["create-calendar",{body:{name:"Synthetic"},confirm:true},201],
        ["create-todo-task-list",{body:{displayName:"Synthetic"},confirm:true},201],
        ["send-mail",{body:{Message:{subject:"acceptedCanary",body:{contentType:"text",content:"synthetic"},toRecipients:[{emailAddress:{address:"testCanary@example.invalid"}}]}},confirm:true},202],
        ["send-mail",{body:{Message:{subject:"subjectCanary",body:{contentType:"text",content:"synthetic"},toRecipients:[{emailAddress:{address:"testCanary@example.invalid"}}]}},confirm:true},429],
      ],
    ];
    for (const [name, args, status, expected] of operations) {
      const response = await rpc("tools/call", { name, arguments: args }, auth);
      const message = await response.json();
      assert.equal(message.result?._meta?.http_status, status, name);
      assert.equal(!!message.result.isError, status === 429);
      if (status === 429) assert.deepEqual(message.result, {
        isError: true,
        _meta: { http_status: 429, error_code: "TooManyRequests" },
        content: [{ type: "text", text: JSON.stringify({
          error: 'Microsoft Graph API error: 429  - {"error":{"code":"TooManyRequests","message":"Slow down"}}',
        }) }],
      });
      if (status === 201 || status === 202) {
        const data = status === 201 ? { id: "synthetic" } : { message: "OK!" };
        assert.deepEqual(message.result, {
          _meta: { http_status: status, response_bytes: status === 201 ? Buffer.byteLength(JSON.stringify(data)) : 0 },
          content: [{ type: "text", text: JSON.stringify(data, null, 2) }],
        });
      }
      if (status === 200) assert.deepEqual(JSON.parse(message.result.content[0].text), expected, name);
    }
    assert.equal((await rpc("tools/list", {}, "Invalid deniedCanary")).status, 401);
    const missing = readOnly ? "send-mail" : "nonexistent-tool";
    const reply = await rpc("tools/call", { name: missing, arguments: { recipient: "testCanary@example.invalid" } });
    assert.equal(reply.status, 200);
    const denied = await reply.json();
    assert(denied.error || denied.result?.isError, "Missing tool must fail");
    assert.match(JSON.stringify(denied), /not found|unknown tool/i);
    assert.equal((await request(downloads + "/mcp")).status, 404);
    for (let i = 1; i <= 61; i++) {
      const response = await request(downloads + "/attachment?t=ticketCanary" + i);
      assert.equal(response.status, i <= 60 ? 404 : 429);
      if (i > 60) assert.match(response.headers.get("ratelimit-policy") ?? "", /^60;w=60/);
      await response.text();
    }
    assert.equal((await request(origin + "/attachment?t=ticketCanary")).status, 404);

    // GET consumes the same per-IP quota without creating a fresh MCP server on every iteration.
    for (; calls < 120; calls++) {
      const response = await request(origin + "/mcp" + query);
      assert.equal(response.status, 405);
      await response.text();
    }
    const capped = await rpc("tools/list", {}, "Bearer differentCanary");
    assert.equal(capped.status, 429);
    assert.match(capped.headers.get("ratelimit-policy") ?? "", /^120;w=60/);
    await capped.text();
    assert.equal(child.exitCode, null);
    assert(readFileSync(join(env.MS365_MCP_LOG_DIR, "error.log")).length > 0, "Expected a logged validation error");
    console.error(readOnly ? "Read-Only" : "Full", names.length, "tools");
    return { readOnly, tools: result.tools, scopes };
  } finally {
    child.kill();
    const timer = setTimeout(() => child.kill("SIGKILL"), 5000);
    const [code] = await closed;
    clearTimeout(timer);
    try {
      assert.notEqual(code, 93, "Unexpected outbound connection");
      assert(logs.length <= 1024 * 1024);
      checkLogs(logs);
      const files = readdirSync(env.MS365_MCP_LOG_DIR);
      for (const file of files) checkLogs(readFileSync(join(env.MS365_MCP_LOG_DIR, file), "utf8"));
      console.error("Checked stdout, stderr and", files.length, "log files");
    } finally {
      rmSync(root, { recursive: true });
    }
  }
}

const listeners = [await test(false), await test(true)];
const policy = JSON.parse(process.env.PERMISSION_GROUPS ??
  readFileSync(new URL("../../infra/m365-permissions.json", import.meta.url), "utf8"));
try {
  checkCatalog(policy, listeners);
  // A digest can also be checked in a read-only container without mounting the repository.
  const data = JSON.stringify(listeners.map(({tools}) => tools));
  const fingerprint = createHash("sha256").update(data).digest("hex");
  if (process.env.DESCRIPTORS_SHA256) assert.equal(fingerprint, process.env.DESCRIPTORS_SHA256);
  if (process.env.CAPTURE_DESCRIPTORS === "-") process.stdout.write(data);
  else if (process.env.CAPTURE_DESCRIPTORS) writeFileSync(process.env.CAPTURE_DESCRIPTORS, data, { flag: "wx" });
  console.error("Descriptor SHA256", fingerprint);
} catch (error) {
  if (!(error instanceof assert.AssertionError)) throw error;
  // Allow the scheduled digest proposal to flag catalog drift. PR checks still fail.
  console.error(error);
  process.exitCode = 78;
}
