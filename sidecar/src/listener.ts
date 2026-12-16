import http from "node:http";
import https from "node:https";
import { randomUUID } from "node:crypto";
import { checkKeys, HttpError, parse } from "./http/request.ts";

export type Row = Record<string, unknown>;
export function record(value: unknown): value is Row {
  return !!value && typeof value === "object" && !Array.isArray(value);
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
    if (_meta?.http_status === 429) throw new HttpError(429);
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
