import http, { type IncomingMessage, type ServerResponse } from "node:http";
import https from "node:https";
import { pipeline } from "node:stream/promises";
import type { Config } from "../config.ts";
import { resolveSelection } from "../permissions.ts";
import { mark } from "../logger.ts";
import { dispatch } from "../dispatch.ts";
import { timeout } from "../analysis-cost.ts";
import { within } from "./deadline.ts";
import { compact } from "./compact.ts";
import { checkKeys, HttpError, json, parse, read } from "./request.ts";
import type { Runtime } from "./server.ts";

const forwarded = ["content-type", "accept", "mcp-protocol-version", "mcp-method", "mcp-name"];
const groupedMethods = new Set([
  "initialize",
  "notifications/initialized",
  "server/discover",
  "ping",
  "tools/list",
  "tools/call",
]);
const maxListBytes = 4 * 1024 * 1024;
function upstream(
  origin: string,
  path: string,
  res: ServerResponse,
  headers: Record<string, string>,
  body?: string,
) {
  return new Promise<IncomingMessage>((resolve, reject) => {
    if (res.destroyed) return reject(new HttpError(400));
    const transport = origin.startsWith("https:") ? https : http;
    const request = transport.request(
      origin + path,
      { agent: false, method: body === undefined ? "GET" : "POST", headers },
      resolve,
    );
    request.on("error", reject);
    request.setTimeout(120000, () => request.destroy(new Error()));
    const abort = () => request.destroy();
    res.once("close", abort);
    request.on("close", () => res.off("close", abort));
    request.end(body);
  });
}
async function relay(response: IncomingMessage, res: ServerResponse, download = false) {
  const status = response.statusCode ?? 502;
  if ((status >= 300 && status < 400) || (!download && status === 401)) {
    response.destroy();
    throw new HttpError(502);
  }
  const mime = response.headers["content-type"]?.split(";")[0]?.trim().toLowerCase();
  const allowed = download
    ? "application/octet-stream"
    : mime === "text/event-stream"
      ? mime
      : "application/json";
  res.writeHead(status, { "Content-Type": allowed });
  await pipeline(response, res);
}
export async function attachment(route: Config["PASSTHROUGH"][number], query: string, res: ServerResponse) {
  res.setHeader("Content-Disposition", "attachment");
  res.setHeader("Content-Security-Policy", "sandbox; default-src 'none'");
  const ticket = /^t=([\w-]{43})$/.exec(query)?.[1];
  if (!ticket) throw new HttpError(400);
  for (const origin of route.origins) {
    const response = await upstream(origin, route.path + "?t=" + ticket, res, {});
    if (response.statusCode !== 404) return relay(response, res, true);
    response.destroy();
  }
  throw new HttpError(404);
}
async function filteredList(
  response: IncomingMessage,
  res: ServerResponse,
  id: string | number,
  allowed: string[],
) {
  // The reviewed listeners return a single JSON reply. Never relay an unfiltered stream or error body.
  try {
    if (response.statusCode !== 200) throw new Error();
    const message = parse(await read(response, maxListBytes, "application/json"));
    const result = message?.result;
    if (
      message?.jsonrpc !== "2.0" ||
      message.id !== id ||
      message.error ||
      !Array.isArray(result?.tools) ||
      (result.nextCursor !== undefined && typeof result.nextCursor !== "string")
    )
      throw new Error();
    const names = new Set(allowed);
    const tools = result.tools.filter((tool: unknown) => {
      if (!tool || typeof tool !== "object" || !("name" in tool) || typeof tool.name !== "string")
        throw new Error();
      return names.has(tool.name);
    });
    json(res, 200, { jsonrpc: "2.0", id, result: { tools, nextCursor: result.nextCursor } });
  } catch {
    response.destroy();
    throw new HttpError(response.statusCode === 429 ? 429 : 502);
  }
}
export async function proxy(req: IncomingMessage, res: ServerResponse, rt: Runtime) {
  const raw = /^Bearer ([\w-]{86})$/i.exec(req.headers.authorization ?? "")?.[1];
  if (!raw) throw new HttpError(401);
  const limit = rt.c.MCP_BODY_LIMIT_BYTES;
  let bytes = Number(req.headers["content-length"] ?? limit);
  const budget = Math.max(limit, 16 * 1024 * 1024);
  let admitted: string | undefined;
  const controller = new AbortController();
  const deadline = Date.now() + timeout;
  const close = () => controller.abort();
  const signal = controller.signal;
  const timer = rt.c.M365_LISTENER_DIGEST ? setTimeout(close, timeout) : undefined;
  if (timer) res.once("close", close);
  const wait = <T>(work: Promise<T>) => (timer ? within(signal, work) : work);
  try {
    const admission = await wait(
      rt.grants.session(raw, (pk) => {
        if (bytes > limit) throw new HttpError(413);
        const count = rt.pending.get(pk) ?? 0;
        if (count >= 4 || rt.bufferedBytes + bytes > budget || !rt.sessions.take(pk, 60, 6000))
          throw new HttpError(429);
        rt.pending.set(pk, count + 1);
        rt.bufferedBytes += bytes;
        admitted = pk;
      }),
    );
    if (res.destroyed) return;
    const body = await wait(
      read(req, admission.preset.startsWith("p2.") ? Math.min(limit, 65536) : limit, "application/json"),
    );
    // A chunked request initially reserves its limit. Release the unused part
    // before reserving space for a filtered tools/list response.
    const used = Math.min(bytes, Buffer.byteLength(body));
    rt.bufferedBytes -= bytes - used;
    bytes = used;
    const rpc = parse(body);
    if (!rpc || typeof rpc !== "object" || Array.isArray(rpc) || rpc.jsonrpc !== "2.0")
      throw new HttpError(400);
    // Reading the body can outlive revocation, rotation or access token expiry.
    const candidate = await wait(rt.grants.session(raw));
    const session = candidate.preset.startsWith("p2.") ? await wait(rt.grants.authoritative(raw)) : candidate;
    mark(res, "mcp_request");
    const selection = resolveSelection(rt.c, rt.scopes, session.preset);
    if (!selection) throw new HttpError(403);
    const { listener, tools } = selection;
    if (session.preset.startsWith("p2.")) {
      if (!rt.c.M365_LISTENER_DIGEST || !tools) throw new HttpError(403);
      if (Buffer.byteLength(body) > 65536) throw new HttpError(413);
      checkKeys(body);
      if (
        rpc.method === "notifications/initialized"
          ? rpc.id !== undefined
          : typeof rpc.id !== "string" && !Number.isSafeInteger(rpc.id)
      )
        throw new HttpError(400);
      if (res.destroyed) return;
      return await compact(req, res, rt.c, session, tools, rpc, (input, progress) =>
        wait(dispatch(rt, raw, session, input, signal, progress, deadline)),
      );
    }
    if (rt.c.PERMISSION_GROUPS) {
      if (!tools || !groupedMethods.has(rpc.method)) throw new HttpError(403);
      if (
        (rpc.method === "notifications/initialized"
          ? rpc.id !== undefined
          : typeof rpc.id !== "string" && !Number.isSafeInteger(rpc.id)) ||
        "result" in rpc ||
        "error" in rpc ||
        (rpc.params !== undefined &&
          (!rpc.params || typeof rpc.params !== "object" || Array.isArray(rpc.params))) ||
        (rpc.method !== "tools/call" && req.headers["mcp-name"] !== undefined) ||
        forwarded.some((key) => (req.headersDistinct[key]?.length ?? 0) > 1)
      )
        throw new HttpError(400);
      if (rpc.method === "tools/list") {
        if (rt.bufferedBytes + maxListBytes > budget) throw new HttpError(429);
        rt.bufferedBytes += maxListBytes;
        bytes += maxListBytes;
      }
    }
    if (
      tools &&
      ((req.headers["mcp-method"] !== undefined && req.headers["mcp-method"] !== rpc.method) ||
        (req.headers["mcp-name"] !== undefined && req.headers["mcp-name"] !== rpc.params?.name))
    )
      throw new HttpError(400);
    if (tools && rpc.method === "tools/call" && !tools.includes(rpc.params?.name)) {
      res.setHeader("WWW-Authenticate", 'Bearer error="insufficient_scope"');
      return json(res, 403, {
        jsonrpc: "2.0",
        id: rpc.id ?? null,
        error: { code: -32601, message: "Tool not allowed" },
      });
    }
    const headers: Record<string, string> = { authorization: "Bearer " + session.access };
    for (const key of forwarded) {
      const value = req.headers[key];
      if (typeof value === "string") headers[key] = value;
    }
    const result = await upstream(listener.origin, "/mcp", res, headers, JSON.stringify(rpc));
    if (rt.c.PERMISSION_GROUPS && tools && rpc.method === "tools/list")
      return await filteredList(result, res, rpc.id, tools);
    await relay(result, res);
  } finally {
    clearTimeout(timer);
    res.off("close", close);
    controller.abort();
    if (admitted) {
      rt.bufferedBytes -= bytes;
      const remaining = rt.pending.get(admitted)! - 1;
      if (remaining) rt.pending.set(admitted, remaining);
      else rt.pending.delete(admitted);
    }
  }
}
