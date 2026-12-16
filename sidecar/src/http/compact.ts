import type { IncomingMessage, ServerResponse } from "node:http";
import { z } from "zod";
import { revision, search, searchSchema } from "../catalog.ts";
import type { Context } from "../dispatch.ts";
import type { Config } from "../config.ts";
import type { Session } from "../store/session-cache.ts";
import { HttpError, json } from "./request.ts";

const modern = "2026-07-28";
const legacy = ["2025-11-25", "2025-06-18", "2025-03-26", "2024-11-05"];
const info = { name: "m365mcp", version: "2" };
const capabilities = { tools: { listChanged: false } };
const instructions =
  "Find operations with search. Request an exact operation for its arguments and revision. Never put data or credentials into programs.";
const metadata = "io.modelcontextprotocol/";
const identifier = z.string().regex(/^[a-z0-9-]{1,100}$/);
const requestId = z.string().regex(/^[A-Za-z0-9_-]{16,80}$/);
const args = z.record(z.string(), z.unknown());
const snapshot = z.strictObject({
  operation: identifier,
  arguments: z.strictObject({}),
});
export const executeSchema = z.discriminatedUnion("kind", [
  z.strictObject({
    kind: z.literal("direct"),
    operation: identifier,
    revision: z.literal(revision),
    arguments: args,
    requestId: requestId.optional(),
    cursor: z.string().max(4096).optional(),
  }),
  z.strictObject({
    kind: z.literal("analysis"),
    revision: z.literal(revision),
    requestId,
    reads: z.array(snapshot).min(1).max(4),
    program: z.string().min(1).max(16384),
    shape: z.literal("daily-v1"),
    from: z.iso.date(),
    days: z.int().min(1).max(31),
  }),
  z.strictObject({ kind: z.literal("status"), ticket: z.string().min(1).max(512) }),
]);
export type Execute = z.infer<typeof executeSchema>;
const { anyOf, oneOf } = z.toJSONSchema(executeSchema, { target: "draft-7" });
export const tools = [
  {
    name: "search",
    description:
      "Search by query or area. Set operation alone for its schema and analysis details. Repeat filters with nextCursor as cursor to get more.",
    inputSchema: z.toJSONSchema(searchSchema, { target: "draft-7" }),
    annotations: { readOnlyHint: true },
  },
  {
    name: "execute",
    description:
      "Call one operation, analyze authorized reads in Azure, or check status. Changes require requestId and human approval. Never retry uncertain changes. Use a fresh requestId per analysis.",
    inputSchema: { type: "object", oneOf: oneOf ?? anyOf },
  },
];
if (!Array.isArray(tools[1]?.inputSchema.oneOf) || Buffer.byteLength(JSON.stringify(tools)) >= 5000)
  throw Error("Invalid MCP tool definitions");

const object = (v: unknown): v is Record<string, unknown> =>
  !!v && typeof v === "object" && !Array.isArray(v);
const clientInfo = (v: unknown) =>
  object(v) && typeof v.name === "string" && !!v.name && typeof v.version === "string";
const only = (v: object, ...keys: string[]) => Object.keys(v).every((k) => keys.includes(k));

export async function compact(
  req: IncomingMessage,
  res: ServerResponse,
  c: Config,
  session: Session,
  names: string[],
  rpc: Record<string, unknown>,
  execute: (input: Execute, progress: Context["progress"]) => Promise<object>,
) {
  const { method, id } = rpc;
  const p = rpc.params ?? {};
  if (
    typeof method !== "string" ||
    !object(p) ||
    !only(rpc, "params", "method", "jsonrpc", "id") ||
    (typeof id === "string" && Buffer.byteLength(id) > 96)
  )
    throw new HttpError(400);
  let streamed = 0;
  const event = (data: object) => "event: message\ndata: " + JSON.stringify(data) + "\n\n";
  function respond(status: number, data: object) {
    if (streamed) res.end(event(data));
    else json(res, status, data);
  }
  const error = (status: number, code: number, message: string, data?: object) =>
    respond(status, { jsonrpc: "2.0", id: id ?? null, error: { code, message, data } });
  const head = req.headers;
  if (head.origin !== undefined && head.origin !== c.PUBLIC_BASE_URL) throw new HttpError(403);
  const version = head["mcp-protocol-version"];
  const meta = p._meta;
  if (meta !== undefined && !object(meta)) throw new HttpError(400);
  const requested = meta?.[metadata + "protocolVersion"];
  if (
    head["mcp-session-id"] !== undefined ||
    (requested === undefined &&
      (meta?.[metadata + "clientInfo"] !== undefined ||
        meta?.[metadata + "clientCapabilities"] !== undefined))
  )
    return error(400, -32020, "Header mismatch");
  const current = version === modern || requested !== undefined || method === "server/discover";
  if (
    ["origin", "mcp-method", "mcp-name", "mcp-protocol-version"].some(
      (h) => (req.headersDistinct[h]?.length ?? 0) > 1,
    ) ||
    Object.keys(head).some((key) => key.startsWith("mcp-param-")) ||
    (head["mcp-method"] !== undefined && head["mcp-method"] !== method) ||
    (head["mcp-name"] !== undefined && (method !== "tools/call" || head["mcp-name"] !== p.name)) ||
    (current &&
      (!version ||
        requested !== version ||
        head["mcp-method"] !== method ||
        (method === "tools/call" && head["mcp-name"] === undefined)))
  )
    return error(400, -32020, "Header mismatch");
  if (version !== undefined && (current ? version !== modern : !legacy.includes(String(version))))
    return error(400, -32022, "Unsupported protocol version", {
      supported: [modern, ...legacy],
      requested: String(version).slice(0, 32),
    });
  if (
    current &&
    (!clientInfo(meta?.[metadata + "clientInfo"]) || !object(meta?.[metadata + "clientCapabilities"]))
  )
    return error(400, -32602, "Missing client metadata");
  const complete = current ? { resultType: "complete", _meta: { [metadata + "serverInfo"]: info } } : {};
  const cache = current ? { cacheScope: "private", ttlMs: 0 } : {};
  function send(result: object, limit = 32768) {
    const reply = { jsonrpc: "2.0", id, result: { ...complete, ...result } };
    if (streamed + Buffer.byteLength(streamed ? event(reply) : JSON.stringify(reply)) > limit)
      return error(200, -32603, "Response too large");
    respond(200, reply);
  }
  if (method === "initialize" && !current) {
    if (!clientInfo(p.clientInfo) || !object(p.capabilities) || typeof p.protocolVersion !== "string")
      return error(400, -32602, "Invalid initialization");
    return send({
      protocolVersion: legacy.includes(p.protocolVersion) ? p.protocolVersion : legacy[0],
      serverInfo: info,
      capabilities,
      instructions,
    });
  }
  if (method === "notifications/initialized" && !current) {
    res.writeHead(202);
    res.end();
    return;
  }
  if (method === "server/discover" && current && only(p, "_meta"))
    return send({ ...cache, supportedVersions: [modern], capabilities, instructions });
  if (method === "ping" && only(p, "_meta")) return send({});
  if (method === "tools/list" && only(p, "_meta")) return send({ ...cache, tools });
  if (method !== "tools/call") return error(404, -32601, "Method not found");
  if (!only(p, "name", "arguments", "_meta") || !object(p.arguments))
    return error(400, -32602, "Invalid arguments");
  const reply = (result: object, limit: number) =>
    send({ content: [{ type: "text", text: JSON.stringify(result) }], structuredContent: result }, limit);
  try {
    if (p.name === "search")
      return reply(
        search(c, session.pk, session.preset, names, p.arguments),
        p.arguments.operation ? 12288 : 4096,
      );
    if (p.name !== "execute") return error(200, -32602, "Unknown tool");
    const envelope = executeSchema.safeParse(p.arguments);
    if (!envelope.success) throw new HttpError(400);
    const token = meta?.progressToken;
    let sequence = 0;
    const progress: Context["progress"] = (stage) => {
      if (
        envelope.data.kind !== "analysis" ||
        sequence >= 3 ||
        !["fetching", "analyzing", "cleaning up"].includes(stage) ||
        !head.accept?.split(",").some((s) => s.trim() === "text/event-stream") ||
        res.destroyed ||
        !(Number.isSafeInteger(token) || (typeof token === "string" && Buffer.byteLength(token) <= 96))
      )
        return;
      const frame = event({
        jsonrpc: "2.0",
        method: "notifications/progress",
        params: { progressToken: token, progress: ++sequence, message: stage },
      });
      if (!streamed) res.writeHead(200, { "content-type": "text/event-stream" });
      streamed += Buffer.byteLength(frame);
      res.write(frame);
    };
    return reply(await execute(envelope.data, progress), 32768);
  } catch (e) {
    if (e instanceof HttpError && e.status === 400) return error(200, -32602, "Invalid arguments");
    if (streamed) return error(200, -32603, "Analysis unavailable");
    throw e;
  }
}
