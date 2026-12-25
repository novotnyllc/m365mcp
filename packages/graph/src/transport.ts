import { Buffer } from "node:buffer";
import { parseUniqueJSON } from "@m365mcp/broker/src/body.ts";
import { abilities, needs, type Ability } from "./abilities.ts";

export type GraphGrant = {
  // What the person turned on. Microsoft's token can allow more, so every request is checked against this.
  abilities: readonly Ability[];
  dispatch<T>(prepare: (bearer: string) => () => Promise<T>): Promise<T>;
};
export type GraphRequest = {
  path: string;
  method?: "GET" | "POST" | "PUT" | "PATCH" | "DELETE";
  query?: Record<string, string | number | boolean>;
  headers?: Record<string, string>;
  body?: unknown;
};
export type GraphResult = {
  status: number; headers: Record<string, string>; body: unknown;
  // Set when a successful read belongs outside the result. Open it with graphDownload.
  download?: { file: boolean; size?: number };
};

export class GraphError extends Error {
  readonly code: "invalid_arguments" | "turned_off" | "subscriptions_blocked" | "too_large" | "provider_error" | "timeout";
  // Graph accepted a request that can make changes, so repeating it is not safe.
  readonly accepted: boolean;
  // For turned_off, what the request needs. Empty when the address is not recognized.
  readonly missing: readonly Ability[];
  constructor(code: GraphError["code"], accepted = false, missing: readonly Ability[] = []) {
    super(code);
    this.code = code;
    this.accepted = accepted;
    this.missing = missing;
  }
}

const graph = "https://graph.microsoft.com";
const inputLimit = 256 * 1024;
const outputLimit = 512 * 1024;
const methods = new Set(["GET", "POST", "PUT", "PATCH", "DELETE"]);
const batchFields = new Set(["id", "method", "url", "headers", "body", "dependsOn", "atomicityGroup"]);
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
      check(!url.searchParams.has(key) && (typeof value === "string" || typeof value === "boolean" || Number.isFinite(value)));
      url.searchParams.append(key, String(value));
    }
  }
  for (const key of url.searchParams.keys()) {
    check(/^[\w$@.-]+$/.test(key) && !/^(?:access_token|authorization|_method|x-http-method(?:-override)?)$/i.test(key));
  }
  check(url.href.length <= 16_384);
  return url;
}

// File names between ":/" and ":" are not part of the route, but only directly after a drive, drive item, site or
// share. Without the closing colon the rest could still be a route. That colon stays, because the next name can follow it directly.
function route(text: string) {
  return text.replace(/(?<=^|:)([^:]*):\/[^:]*:/g, (all, before: string) =>
    /\/(?:drives?|sites|shares|filesfolder)(?=[/(]|$)/i.test(before) &&
    /\/(?:drive|root|driveitem|filesfolder|(?:drives|sites|shares|items|special)(?:\/[^/]+|\([^/]+\)))$/i.test(before) ? before + ":" : all);
}

// A route segment, unless its name goes on, as in subscriptions.txt or subscriptions@example.com.
const segment = (name: string) => new RegExp("[/:][\\s\\p{C}]*(?:microsoft\\.graph\\.)*" + name + "(?![.@-]*[\\p{L}\\p{N}_])", "iu");
const subscription = segment("subscriptions");
const batches = segment("\\$batch");

// Compatibility forms such as fullwidth letters become plain, invisible characters disappear and dotless i becomes I.
function fold(text: string) {
  // One character at a time, because normalizing a whole text can take time that grows with the square of its length.
  // Only a single character ever becomes plain letters, so nothing is missed.
  return text.replace(/\P{ASCII}/gu, character => character.normalize("NFKC"))
    .replace(/[\p{Cf}\p{Default_Ignorable_Code_Point}]/gu, "").toUpperCase();
}

// Microsoft could decode an address again, so the name counts after each decoding. No ordinary address needs a fourth.
function leads(text: string, name: RegExp) {
  for (let depth = 0; depth < 4; depth++) {
    const decoded = text.replace(/(?:%[\da-f]{2})+/gi, run => Buffer.from(run.replaceAll("%", ""), "hex").toString());
    if (depth && decoded === text) return false;
    text = decoded;
    // An unchecked batch would skip every rule, so a file path is no exception for it.
    const visible = name === batches ? text : route(text);
    if (name.test(visible) || name.test(fold(visible))) return true;
  }
  return true;
}

// A subscription makes Microsoft send later mail and messages to an outside address without the agent.
// Permissions that only read allow it, so no access level can prevent it.
function subscriptions(url: URL, method: string, body: unknown, type: string | null) {
  if (method === "GET") return;
  // Drive items and lists have their own subscriptions, so refuse every route with that segment.
  // Anything else with this name can be reached by its ID.
  let found = leads(url.pathname, subscription);
  // Text marked as JSON could still be read as JSON.
  if (typeof body === "string" && /json/i.test(type?.trim() || "json")) {
    try { body = JSON.parse(body.trim()); } catch { /* It stays text. */ }
  }
  // A new resource can contain a subscription or link to one. Only names and link targets count, never other text.
  JSON.stringify(body, (key, value: unknown) => {
    key = fold(key);
    found ||= /^\s*subscriptions\s*(?:@|$)/iu.test(key) || (/@(?:odata\.)?(?:bind|id)\s*$/i.test(key) &&
      [value].flat().some(target => typeof target === "string" && leads("/" + target, subscription)));
    return value;
  });
  if (found) throw new GraphError("subscriptions_blocked");
}

function permitted(selected: readonly Ability[], request: Pick<GraphRequest, "method" | "body">, url: URL, prefer?: string | null) {
  if (abilities.every(ability => selected.includes(ability))) return;
  const wanted = needs(request, url, prefer ?? "");
  const missing = wanted?.filter(ability => !selected.includes(ability));
  if (!missing || missing.length) throw new GraphError("turned_off", false, missing);
}

// Only native JSON batches of same-service relative requests. Graph supplies
// the outer credential to each part. Do not allow nested header overrides.
function batch(url: URL, method: string, body: unknown, selected: readonly Ability[]) {
  if (!leads(url.pathname, batches)) return false;
  check(method === "POST" && /^\/(beta|v1\.0)\/\$batch$/.test(url.pathname) && object(body) &&
    Object.keys(body).length === 1 && Array.isArray(body.requests) && body.requests.length > 0 && body.requests.length <= 20);
  for (const part of body.requests) {
    // Refuse other fields, because a service that ignores case could read a second method or address.
    check(object(part) && Object.keys(part).every(key => batchFields.has(key)) && typeof part.method === "string" && methods.has(part.method) &&
      typeof part.url === "string" && /^\/[^/]/.test(part.url));
    const target = address("/" + url.pathname.split("/")[1] + part.url);
    const headers = requestHeaders(part.headers);
    subscriptions(target, part.method, part.body, headers.get("content-type"));
    check(!leads(target.pathname, batches));
    // The text could be an encoded JSON body, which is not read here.
    check(typeof part.body !== "string" || !/json/i.test(headers.get("content-type")?.trim() || "json"));
    permitted(selected, part as GraphRequest, target, headers.get("prefer"));
  }
  return true;
}

function prepare(input: unknown, readOnly: boolean, selected: readonly Ability[]) {
  check(object(input) && Object.keys(input).every(k => ["path", "method", "query", "body", "headers"].includes(k)));
  const { method = "GET", path, query, body, headers: fields } = input;
  check(typeof method === "string" && methods.has(method) && (!readOnly || method === "GET"));
  if (Buffer.byteLength(JSON.stringify(input)) > inputLimit) throw new GraphError("too_large");
  const url = address(path, query);
  const headers = requestHeaders(fields);
  if (readOnly) check(!/redeemSharingLink/i.test(headers.get("prefer") ?? ""));
  subscriptions(url, method, body, headers.get("content-type"));
  // Graph could apply a batch's own preference to every part.
  if (batch(url, method, body, selected)) check(!/redeemSharingLink/i.test(headers.get("prefer") ?? ""));
  else permitted(selected, { method: method as GraphRequest["method"], body }, url, headers.get("prefer"));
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
  // Compression would hide the exact length of a file.
  if (method === "GET") headers.set("accept-encoding", "identity");
  return { url, headers, method, content };
}

function checked(input: unknown, selected: readonly Ability[], readOnly = false) {
  try { return prepare(input, readOnly, selected); }
  catch (error) { throw error instanceof GraphError ? error : new GraphError("invalid_arguments"); }
}

function outgoing({ url, headers, method, content }: ReturnType<typeof prepare>, bearer: string, signal: AbortSignal) {
  headers.set("authorization", "Bearer " + bearer);
  return new Request(url.href, { method, headers, body: content, redirect: "manual", signal });
}

function exactLength({ headers }: Response) {
  const length = headers.get("content-length") ?? "";
  return !headers.has("content-encoding") && /^\d{1,15}$/.test(length) ? Number(length) : undefined;
}

function isJSON(type: string) {
  return /(?:\/|\+)json\s*(?:;|$)/i.test(type);
}

function isText(type: string) {
  return isJSON(type) || /^text\/|(?:\/|\+)xml\b/i.test(type);
}

// The body stays out of the result because it is a file, is too large or the caller asked for a link.
const omitted = Symbol();

async function responseBody(response: Response, signal: AbortSignal, bearer: string, omit: boolean) {
  if (!response.body) return null;
  const reader = response.body.getReader();
  const cancel = () => { void reader.cancel().catch(() => {}); };
  signal.addEventListener("abort", cancel, { once: true });
  try {
    if (response.status >= 300 && response.status < 400) return null;
    if (Number(response.headers.get("content-length")) > outputLimit) return omitted;
    const bytes = new Uint8Array(outputLimit);
    let size = 0;
    for (;;) {
      signal.throwIfAborted();
      const part = await reader.read();
      if (part.done) break;
      if (!part.value.length) throw new GraphError("provider_error");
      if (omit || size + part.value.length > outputLimit) return omitted;
      bytes.set(part.value, size);
      size += part.value.length;
    }
    if (!size) return null;
    const type = response.headers.get("content-type") ?? "";
    const data = bytes.subarray(0, size);
    if (Buffer.from(data.buffer, 0, size).includes(bearer)) throw new GraphError("provider_error");
    if (isJSON(type)) return parseUniqueJSON(new TextDecoder("utf-8", { fatal: true }).decode(data));
    return new TextDecoder().decode(data);
  } finally {
    signal.removeEventListener("abort", cancel);
    cancel();
  }
}

// Graph evaluates the delegated token. Never retry here, even on timeout:
// the service may already have committed a write.
export async function graphRequest(grant: GraphGrant, input: unknown, signal?: AbortSignal,
  options?: { readOnly?: boolean; link?: boolean }): Promise<GraphResult> {
  const prepared = checked(input, grant.abilities, options?.readOnly);
  const { method, url } = prepared;
  check(!options?.link || method === "GET");
  const timeout = AbortSignal.timeout(15_000);
  const stop = signal ? AbortSignal.any([timeout, signal]) : timeout;
  if (stop.aborted) throw new GraphError("timeout");
  return grant.dispatch(bearer => {
    const request = outgoing(prepared, bearer, stop);
    return async () => {
      let accepted = false;
      try {
        stop.throwIfAborted();
        const response = await fetch(request);
        if (response.redirected) {
          void response.body?.cancel().catch(() => {});
          throw new GraphError("provider_error");
        }
        accepted = response.ok && method !== "GET";
        const safe: Record<string, string> = {};
        for (const name of ["content-type", "content-range", "etag", "retry-after", "request-id", "preference-applied"]) {
          const value = response.headers.get(name);
          if (value) safe[name] = value;
        }
        const text = isText(safe["content-type"] ?? "");
        const file = !text || /\/\$value$/i.test(decodeURIComponent(url.pathname));
        const body = await responseBody(response, stop, bearer, !text || (response.ok && (file || options?.link === true)));
        stop.throwIfAborted();
        const result = { status: response.status, headers: safe, body: body === omitted ? null : body };
        const wire = JSON.stringify(result);
        if (wire.includes(bearer)) throw new GraphError("provider_error");
        if (body !== omitted && Buffer.byteLength(wire) <= outputLimit) return result;
        if (!response.ok && !text) return result;
        if (!response.ok || method !== "GET") throw new GraphError("too_large");
        // Live JSON can change before the link is opened. A file keeps its size.
        return { ...result, body: null, download: { file, size: file && response.status === 200 ? exactLength(response) : undefined } };
      } catch (error) {
        const code = stop.aborted ? "timeout" : error instanceof GraphError ? error.code : "provider_error";
        throw new GraphError(code, accepted);
      }
    };
  });
}

// Holds back enough of each part to find a credential split between two, before any of it is passed on.
function withhold(bearer: string) {
  let held = Buffer.alloc(0);
  return new TransformStream<Uint8Array, Uint8Array>({
    transform(part, controller) {
      held = Buffer.concat([held, part]);
      if (held.includes(bearer)) throw new GraphError("provider_error");
      const ready = held.length - bearer.length + 1;
      if (ready <= 0) return;
      controller.enqueue(held.subarray(0, ready));
      held = held.subarray(ready);
    },
    flush(controller) { if (held.length) controller.enqueue(held); },
  });
}

// Repeat a read and pass its original bytes on. Only the wait for Graph to answer is timed.
export async function graphDownload(grant: GraphGrant, input: unknown, expected?: number, signal?: AbortSignal): Promise<ReadableStream | null> {
  const prepared = checked(input, grant.abilities);
  const { method, headers } = prepared;
  check(method === "GET");
  // A link gives the whole file. The first read already redeemed any sharing link.
  headers.delete("range");
  if (/redeemSharingLink/i.test(headers.get("prefer") ?? "")) headers.delete("prefer");
  const stop = new AbortController();
  const stopped = signal ? AbortSignal.any([signal, stop.signal]) : stop.signal;
  const timer = setTimeout(() => stop.abort(), 15_000);
  try {
    return await grant.dispatch(bearer => {
      const request = outgoing(prepared, bearer, stopped);
      return async () => {
        const response = await fetch(request);
        const size = exactLength(response) ?? expected;
        if (response.status !== 200 || response.redirected || (expected !== undefined && size !== expected)) throw new GraphError("provider_error");
        const body = response.body?.pipeThrough(withhold(bearer)) ?? null;
        return size === undefined ? body : body?.pipeThrough(new FixedLengthStream(size)) ?? null;
      };
    });
  } catch (error) {
    stop.abort();
    throw error;
  } finally {
    clearTimeout(timer);
  }
}
