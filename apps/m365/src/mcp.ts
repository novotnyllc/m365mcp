import { Buffer } from "node:buffer";
import {
  ClientCapabilitiesSchema, ImplementationSchema, InitializeRequestParamsSchema, JSONRPCRequestSchema,
} from "@modelcontextprotocol/sdk/types.js";
import { z } from "zod";
import { boundedText, parseUniqueJSON } from "@m365mcp/broker/src/body.ts";
import type { Grant } from "@m365mcp/broker/src/oauth.ts";
import { object } from "@m365mcp/graph/src/mail.ts";
import type { CursorStore, MailReader } from "@m365mcp/graph/src/transport.ts";
import type { Registration } from "./registration.ts";
import type { Programs } from "./loader.ts";
import { call, message, tools, type Changes } from "./tools.ts";

const current = "2026-07-28";
const legacy = ["2025-11-25", "2025-06-18"];
const supported = [current, ...legacy];
export const serverInfo = {
  name: "m365mcp", version: "1.0.0",
  title: "Productivity Connector", description: "Connect your Microsoft 365 work account.",
} satisfies z.infer<typeof ImplementationSchema>;
const capabilities = { tools: {}, experimental: { "codex/tool-catalog-cache": { cacheable: false } } };
const instructions = "Ask if the account is unclear. Check get_me when needed. Discover with {} for missing tasks. Explain reconnect only for the requested option. Never switch accounts or retry changes.";
const cache = { cacheScope: "private", ttlMs: 0 };
const versionField = "io.modelcontextprotocol/protocolVersion";
const capabilitiesField = "io.modelcontextprotocol/clientCapabilities";
const metadata = z.strictObject({
  [versionField]: z.string().optional(),
  [capabilitiesField]: ClientCapabilitiesSchema.optional(),
  "io.modelcontextprotocol/clientInfo": ImplementationSchema.optional(),
  "openai/readOnly": z.boolean().optional(),
  "openai/locale": z.string().max(35).optional(),
  progressToken: z.union([z.string().min(1).max(128), z.int()]).optional(),
});
const callMetadata = metadata.extend({ threadId: z.uuid().optional() });
const raw = z.custom<Record<string, unknown>>(object);
const rpc = JSONRPCRequestSchema.extend({
  id: JSONRPCRequestSchema.shape.id.optional(),
  params: raw.optional(),
});
const empty = z.strictObject({ _meta: metadata.optional() });
const initialize = InitializeRequestParamsSchema.strict().extend(empty.shape);
const invocation = z.strictObject({ _meta: callMetadata.optional(), name: z.string(), arguments: raw.optional() });
const privateHeaders = { "Cache-Control": "private, no-store" };

function error(status: number, code: number, message: string, id?: number | string, data?: object) {
  return Response.json({ jsonrpc: "2.0", id, error: { code, message, data } }, { status, headers: privateHeaders });
}

function accepts(headers: Headers) {
  const media = headers.get("accept")?.toLowerCase().split(",").map(value => value.trim());
  return media?.includes("application/json") && media.includes("text/event-stream");
}

// SDK v1 handles the legacy envelopes. Modern HTTP carries metadata on each request, without a session.
export async function mcp(
  request: Request, grant: Grant, mail: Pick<MailReader, "read">, store: CursorStore,
  changes?: Changes, programs?: Pick<Programs, "enabled" | "run">,
  staged?: { selected: Registration; searchStore: CursorStore },
) {
  const { headers } = request;
  if (headers.has("origin") && headers.get("origin") !== new URL(request.url).origin) {
    return new Response(null, { status: 403, headers: privateHeaders });
  }
  if (request.method !== "POST") {
    return new Response(null, { status: 405, headers: { ...privateHeaders, Allow: "POST" } });
  }
  if (!/^application\/json(?:\s*;\s*charset=utf-8)?$/i.test(headers.get("content-type") ?? "")) {
    return error(415, -32600, "Expected JSON");
  }
  if (!accepts(headers)) return error(406, -32600, "Accept application/json and text/event-stream");

  let body: unknown;
  try {
    body = parseUniqueJSON(await boundedText(request, 32768));
  } catch {
    return error(400, -32700, "Invalid JSON");
  }
  const parsed = rpc.safeParse(body);
  if (!parsed.success) return error(400, -32600, "Invalid request");
  const { method, params = {}, id } = parsed.data;
  if ((id === undefined) !== (method === "notifications/initialized") ||
      (typeof id === "string" && Buffer.byteLength(JSON.stringify(id)) > 128)) {
    return error(400, -32600, "Invalid request ID");
  }
  const invalid = () => error(400, -32602, "Invalid parameters", id);
  const mismatch = () => error(400, -32020, "Header mismatch", id);
  const meta = (method === "tools/call" ? callMetadata : metadata).safeParse(params._meta ?? {});
  if (!meta.success) return invalid();
  const version = headers.get("mcp-protocol-version");
  const declared = meta.data[versionField];
  const modern = version === current;
  const methodHeader = headers.get("mcp-method");
  const nameHeader = headers.get("mcp-name");
  if ((modern || methodHeader !== null) && methodHeader !== method) return mismatch();
  if (method === "tools/call" ? (modern || nameHeader !== null) && nameHeader !== params.name : nameHeader !== null) {
    return mismatch();
  }
  if (declared !== undefined && declared !== version) return mismatch();
  if (method === "initialize" && !modern) {
    const init = initialize.safeParse(params);
    if (!init.success || declared !== undefined || !/^\d{4}-\d{2}-\d{2}$/.test(init.data.protocolVersion)) return invalid();
    if (version !== null && version !== init.data.protocolVersion) return mismatch();
    const requested = init.data.protocolVersion;
    return done({ protocolVersion: legacy.includes(requested) ? requested : legacy[0], capabilities, serverInfo, instructions });
  }
  if (version === null) return mismatch();
  if (!supported.includes(version)) {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(version)) return mismatch();
    return error(400, -32022, "Unsupported protocol version", id, { supported, requested: version });
  }
  if (modern && (!declared || !meta.data[capabilitiesField])) return invalid();
  if (!modern && declared !== undefined) return mismatch();

  grant.recheck();
  if (method === "tools/call") {
    const invocationParams = invocation.safeParse(params);
    if (!invocationParams.success) return invalid();
    const { name, arguments: input = {} } = invocationParams.data;
    const result = await call(grant, mail, store, name, input, {
      changes, programs, ...staged, signal: request.signal, readOnly: meta.data["openai/readOnly"],
    });
    if (!result) return invalid();
    const limit = name !== "microsoft365_discover" ? 32768 : "op" in input ? 12288 : 4096;
    return done(result, limit);
  }
  if (!empty.safeParse(params).success) return invalid();
  if (method === "notifications/initialized" && !modern) return new Response(null, { status: 202, headers: privateHeaders });
  if (method === "server/discover" && modern) {
    return done({ supportedVersions: supported, capabilities, instructions, ...cache, _meta: { "io.modelcontextprotocol/serverInfo": serverInfo } });
  }
  if (method === "ping") return done({});
  if (method === "tools/list") return done({ tools: tools(grant, programs?.enabled, staged?.selected), ...(modern && cache) });
  return error(modern ? 404 : 200, -32601, "Method not found", id);

  function done(value: object, limit = 32768) {
    const encode = (result: object) => JSON.stringify({
      jsonrpc: "2.0", id, result: modern ? { resultType: "complete", ...result } : result,
    });
    const data = encode(value);
    grant.recheck();
    return new Response(Buffer.byteLength(data) <= limit ? data : encode(message("too_large", true)), {
      headers: { ...privateHeaders, "Content-Type": "application/json" },
    });
  }
}
