import { Buffer } from "node:buffer";
import { parseUniqueJSON } from "@m365mcp/broker/src/body.ts";

export type GraphGrant = {
  scopes: readonly string[];
  dispatch<T>(prepare: (bearer: string) => () => Promise<T>): Promise<T>;
};
export type GraphRequest = {
  path: string;
  method?: "GET" | "POST" | "PUT" | "PATCH" | "DELETE";
  query?: Record<string, string | number | boolean>;
  headers?: Record<string, string>;
  body?: unknown;
};
export type GraphResult = { status: number; headers: Record<string, string>; body: unknown };

export class GraphError extends Error {
  readonly code: "invalid_arguments" | "too_large" | "provider_error" | "timeout";
  constructor(code: GraphError["code"]) {
    super(code);
    this.code = code;
  }
}

const graph = "https://graph.microsoft.com";
const inputLimit = 256 * 1024;
const outputLimit = 512 * 1024;
const methods = new Set(["GET", "POST", "PUT", "PATCH", "DELETE"]);
const allowed = new Set(["accept", "content-type", "prefer", "consistencylevel", "if-match",
  "if-none-match", "range", "content-range", "workbook-session-id"]);

function object(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null && !Array.isArray(value) &&
    (Object.getPrototypeOf(value) === Object.prototype || Object.getPrototypeOf(value) === null);
}
function check(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("invalid_arguments");
}

function requestHeaders(value: unknown) {
  const headers = new Headers();
  if (value === undefined) return headers;
  check(object(value));
  for (const [key, content] of Object.entries(value)) {
    check(allowed.has(key.toLowerCase()) && !headers.has(key) && typeof content === "string" &&
      /^[\x20-\x7e]{1,4096}$/.test(content));
    headers.set(key, content);
  }
  return headers;
}

function address(path: unknown, query?: unknown) {
  check(typeof path === "string" && path.isWellFormed());
  const relative = path.startsWith(graph + "/") ? path.slice(graph.length) : path;
  check(/^\/(?:v1\.0|beta)\/[^/?]/.test(relative) && !/[\\#\p{Cc}]/u.test(relative));
  const url = new URL(graph + relative);
  check(url.origin === graph && /^\/(?:v1\.0|beta)\/[^/]/.test(url.pathname));
  for (const segment of relative.split("?")[0]!.split("/")) {
    const value = decodeURIComponent(segment);
    check(value !== "." && value !== ".." && !/[\\\p{Cc}]/u.test(value));
  }
  if (query !== undefined) {
    check(object(query));
    for (const [key, value] of Object.entries(query)) {
      check(/^[\w$@.-]+$/.test(key) && !url.searchParams.has(key) &&
        (typeof value === "string" || typeof value === "boolean" || Number.isFinite(value)));
      url.searchParams.append(key, String(value));
    }
  }
  for (const key of url.searchParams.keys()) {
    check(!/^(?:access_token|authorization|_method|x-http-method(?:-override)?)$/i.test(key));
  }
  check(url.href.length <= 16_384);
  return url;
}

// Only native JSON batches of same-service relative requests. Graph supplies
// the outer credential to each part. Do not allow nested header overrides.
function batch(url: URL, method: string, body: unknown) {
  if (!/\/\$batch(?:\/|$)/i.test(decodeURIComponent(url.pathname))) return;
  check(method === "POST" && /^\/(beta|v1\.0)\/\$batch$/.test(url.pathname) && object(body) &&
    Array.isArray(body.requests) && body.requests.length > 0 && body.requests.length <= 20);
  for (const part of body.requests) {
    check(object(part) && typeof part.method === "string" && methods.has(part.method) &&
      typeof part.url === "string" && /^\/[^/]/.test(part.url));
    const path = address("/" + url.pathname.split("/")[1] + part.url).pathname;
    check(!/\/\$batch(?:\/|$)/i.test(decodeURIComponent(path)));
    requestHeaders(part.headers);
  }
}

function prepare(input: unknown, readOnly: boolean) {
  check(object(input) && Object.keys(input).every(k => ["path", "method", "query", "body", "headers"].includes(k)));
  const { method = "GET", path, query, body, headers: fields } = input;
  check(typeof method === "string" && methods.has(method) && (!readOnly || method === "GET"));
  if (Buffer.byteLength(JSON.stringify(input)) > inputLimit) throw new GraphError("too_large");
  const url = address(path, query);
  const headers = requestHeaders(fields);
  if (readOnly) check(!/redeemSharingLink/i.test(headers.get("prefer") ?? ""));
  batch(url, method, body);
  let content: string | undefined;
  if (body !== undefined) {
    check(method !== "GET");
    if (!headers.has("content-type")) headers.set("content-type", "application/json");
    if (isJSON(headers.get("content-type")!)) {
      content = JSON.stringify(body, (_, value: unknown) => {
        check(value !== undefined && (typeof value !== "number" || Number.isFinite(value)));
        return value;
      });
      check(content !== undefined);
    } else {
      check(typeof body === "string");
      content = body;
    }
  }
  return { url, headers, method, content };
}

function isJSON(type: string) {
  return /(?:\/|\+)json\s*(?:;|$)/i.test(type);
}

async function responseBody(response: Response, signal: AbortSignal, bearer: string) {
  if (!response.body) return null;
  const reader = response.body.getReader();
  const cancel = () => { void reader.cancel().catch(() => {}); };
  signal.addEventListener("abort", cancel, { once: true });
  try {
    if (response.status >= 300 && response.status < 400) return null;
    if (Number(response.headers.get("content-length")) > outputLimit) throw new GraphError("too_large");
    const bytes = new Uint8Array(outputLimit);
    let size = 0;
    for (;;) {
      signal.throwIfAborted();
      const part = await reader.read();
      if (part.done) break;
      if (!part.value.length) throw new GraphError("provider_error");
      if (size + part.value.length > outputLimit) throw new GraphError("too_large");
      bytes.set(part.value, size);
      size += part.value.length;
    }
    if (!size) return null;
    const type = response.headers.get("content-type") ?? "";
    const data = bytes.subarray(0, size);
    if (Buffer.from(data.buffer, 0, size).includes(bearer)) throw new GraphError("provider_error");
    if (isJSON(type)) return parseUniqueJSON(new TextDecoder("utf-8", { fatal: true }).decode(data));
    if (/^text\/|(?:\/|\+)xml\b/i.test(type)) return new TextDecoder().decode(data);
    return { base64: Buffer.from(data).toString("base64") };
  } finally {
    signal.removeEventListener("abort", cancel);
    cancel();
  }
}

// Graph evaluates the delegated token. Never retry here, even on timeout:
// the service may already have committed a write.
export async function graphRequest(grant: GraphGrant, input: unknown, signal?: AbortSignal,
  options?: { readOnly?: boolean }): Promise<GraphResult> {
  let prepared: ReturnType<typeof prepare>;
  try { prepared = prepare(input, options?.readOnly === true); }
  catch (error) { throw error instanceof GraphError ? error : new GraphError("invalid_arguments"); }
  const timeout = AbortSignal.timeout(15_000);
  const stop = signal ? AbortSignal.any([timeout, signal]) : timeout;
  if (stop.aborted) throw new GraphError("timeout");
  return grant.dispatch(bearer => {
    const { url, headers, method, content } = prepared;
    headers.set("authorization", "Bearer " + bearer);
    const request = new Request(url.href, { method, headers, body: content, redirect: "manual", signal: stop });
    return async () => {
      try {
        stop.throwIfAborted();
        const response = await fetch(request);
        if (response.redirected) {
          void response.body?.cancel().catch(() => {});
          throw new GraphError("provider_error");
        }
        const safe: Record<string, string> = {};
        for (const name of ["content-type", "content-range", "etag", "retry-after", "request-id", "preference-applied"]) {
          const value = response.headers.get(name);
          if (value) safe[name] = value;
        }
        const result = { status: response.status, headers: safe, body: await responseBody(response, stop, bearer) };
        stop.throwIfAborted();
        const wire = JSON.stringify(result);
        if (Buffer.byteLength(wire) > outputLimit) throw new GraphError("too_large");
        if (wire.includes(bearer)) throw new GraphError("provider_error");
        return result;
      } catch (error) {
        if (stop.aborted) throw new GraphError("timeout");
        throw error instanceof GraphError ? error : new GraphError("provider_error");
      }
    };
  });
}
