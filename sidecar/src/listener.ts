import http from "node:http";
import https from "node:https";
import { randomUUID } from "node:crypto";
import { z } from "zod";
import { checkKeys, HttpError, parse } from "./http/request.ts";

export type Row = Record<string, unknown>;
export function record(value: unknown): value is Row {
  return !!value && typeof value === "object" && !Array.isArray(value);
}

// Only the pinned listener's complete Graph rejection can release a write guard.
// A transport 429 or a contradictory success payload leaves dispatch uncertain.
export class GraphThrottle extends HttpError {
  constructor() {
    super(429);
  }
}
const textContent = z.tuple([z.strictObject({ type: z.literal("text"), text: z.string() })]);
const writeSuccess = z.strictObject({
  isError: z.literal(false).optional(),
  _meta: z.union([
    z.strictObject({ http_status: z.literal(201), response_bytes: z.int().positive() }),
    z.strictObject({ http_status: z.literal(202), response_bytes: z.literal(0) }),
  ]),
  content: textContent,
});
const throttle = z.strictObject({
  isError: z.literal(true),
  _meta: z.strictObject({ http_status: z.literal(429), error_code: z.literal("TooManyRequests") }),
  content: textContent,
});
function confirmedThrottle(reply: Row) {
  const parsed = throttle.safeParse(reply);
  if (!parsed.success) return false;
  const text = parsed.data.content[0].text;
  checkKeys(text);
  const payload = z.strictObject({ error: z.string() }).parse(parse(text));
  const body = /^Microsoft Graph API error: 429 (?:Too Many Requests)? - (.+)$/s.exec(payload.error)?.[1];
  if (!body) return false;
  checkKeys(body);
  return z.strictObject({
    error: z.strictObject({
      code: z.literal("TooManyRequests"),
      message: z.string().min(1),
      innerError: z.record(z.string(), z.unknown()).optional(),
    }),
  }).safeParse(parse(body)).success;
}

// A single request, independent of client-controlled headers, routing and IDs.
// No pooled socket retries, redirects, status polling or implicit follow-up calls.
export async function invoke(
  origin: string,
  access: string,
  name: string,
  args: Row,
  signal: AbortSignal,
  status = 200,
): Promise<Row> {
  const id = randomUUID();
  const body = JSON.stringify({
    jsonrpc: "2.0",
    id,
    method: "tools/call",
    params: { name, arguments: args },
  });
  const response = await new Promise<http.IncomingMessage>((resolve, reject) => {
    const client = origin.startsWith("https:") ? https : http;
    const req = client.request(
      origin + "/mcp",
      {
        method: "POST",
        agent: false,
        signal,
        headers: {
          authorization: "Bearer " + access,
          "content-type": "application/json",
          "content-length": Buffer.byteLength(body),
          accept: "application/json, text/event-stream",
          "mcp-protocol-version": "2025-11-25",
        },
      },
      resolve,
    );
    req.on("error", reject);
    req.end(body);
  }).catch(() => {
    throw new HttpError(502);
  });
  try {
    if (response.statusCode === 429) throw new HttpError(429);
    const mime = response.headers["content-type"]?.split(";")[0]?.trim().toLowerCase();
    if (
      response.statusCode !== 200 ||
      !["application/json", "text/event-stream"].includes(mime ?? "") ||
      response.headers["content-encoding"] ||
      (response.headersDistinct["content-type"]?.length ?? 0) !== 1
    )
      throw Error();
    const parts: Buffer[] = [];
    let size = 0;
    for await (const chunk of response) {
      if ((size += chunk.length) > 1024 * 1024) throw Error();
      parts.push(chunk);
    }
    if (!response.complete || signal.aborted) throw Error();
    let text = new TextDecoder("utf-8", { fatal: true }).decode(Buffer.concat(parts));
    if (mime === "text/event-stream") {
      const event = /^(?:event: ?message\r?\n)?data: ?([^\r\n]+)\r?\n\r?\n$/.exec(text);
      if (!event) throw Error();
      text = event[1]!;
    }
    const rpc = parse(text);
    checkKeys(text);
    if (rpc?.jsonrpc !== "2.0" || rpc.id !== id || "error" in rpc || !record(rpc.result)) throw Error();
    const { content, _meta, isError } = rpc.result;
    if (status !== 200 && Object.keys(rpc).length !== 3) throw Error();
    if (_meta?.http_status === 429) {
      if (status !== 200 && confirmedThrottle(rpc.result))
        throw new GraphThrottle();
      throw new HttpError(429);
    }
    if (status !== 200 && !writeSuccess.safeParse(rpc.result).success) throw Error();
    if (
      _meta?.http_status !== status ||
      (isError !== undefined && isError !== false) ||
      !Array.isArray(content) ||
      content.length !== 1 ||
      content[0]?.type !== "text" ||
      typeof content[0].text !== "string"
    )
      throw Error();
    const result = parse(content[0].text);
    checkKeys(content[0].text);
    if (!record(result) || "error" in result) throw Error();
    return result;
  } catch (error) {
    throw error instanceof HttpError && error.status === 429 ? error : new HttpError(502);
  } finally {
    response.destroy();
  }
}

export { directResult, directSelect } from "./direct-results.ts";
