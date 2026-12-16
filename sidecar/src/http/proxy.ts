import http, { type IncomingMessage, type ServerResponse } from "node:http";
import https from "node:https";
import { pipeline } from "node:stream/promises";
import type { Config } from "../config.ts";
import { HttpError, json, parse, read } from "./request.ts";
import type { Runtime } from "./server.ts";

const forwarded = ["content-type", "accept", "mcp-protocol-version", "mcp-method", "mcp-name"];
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
  if (status >= 300 && status < 400) {
    response.destroy();
    throw new HttpError(502);
  }
  const mime = response.headers["content-type"]?.split(";")[0]?.trim().toLowerCase();
  const allowed = download ? "application/octet-stream" : mime === "text/event-stream" ? mime : "application/json";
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
export async function proxy(req: IncomingMessage, res: ServerResponse, rt: Runtime) {
  const raw = /^Bearer ([\w-]{86})$/i.exec(req.headers.authorization ?? "")?.[1];
  if (!raw) throw new HttpError(401);
  const session = await rt.grants.session(raw);
  const preset = rt.c.PRESETS.find((p) => p.name === session.preset);
  if (!preset || session.scopes.some((s) => !rt.scopes.get(preset.name)?.includes(s))) throw new HttpError(403);
  const count = rt.pending.get(session.pk) ?? 0;
  if (count >= 4 || !rt.sessions.take(session.pk, 120, 6000)) throw new HttpError(429);
  rt.pending.set(session.pk, count + 1);
  try {
    const rpc = parse(await read(req, rt.c.MCP_BODY_LIMIT_BYTES, "application/json"));
    if (!rpc || typeof rpc !== "object" || Array.isArray(rpc) || rpc.jsonrpc !== "2.0") throw new HttpError(400);
    if (
      preset.tools &&
      ((req.headers["mcp-method"] && req.headers["mcp-method"] !== rpc.method) ||
        (req.headers["mcp-name"] && req.headers["mcp-name"] !== rpc.params?.name))
    )
      throw new HttpError(400);
    if (preset.tools && rpc.method === "tools/call" && !preset.tools.includes(rpc.params?.name)) {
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
    const result = await upstream(preset.origin, "/mcp", res, headers, JSON.stringify(rpc));
    await relay(result, res);
  } finally {
    const remaining = rt.pending.get(session.pk)! - 1;
    if (remaining) rt.pending.set(session.pk, remaining);
    else rt.pending.delete(session.pk);
  }
}
