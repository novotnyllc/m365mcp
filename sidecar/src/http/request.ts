import type { IncomingMessage, ServerResponse } from "node:http";

export class HttpError extends Error {
  status: number;
  constructor(status: number) {
    super();
    this.status = status;
  }
}
export function acceptsHtml(req: IncomingMessage) {
  return req.headers.accept?.split(",").some((type) => type.split(";")[0]?.trim() === "text/html");
}
export function json(res: ServerResponse, status: number, value: unknown) {
  res.writeHead(status, { "Content-Type": "application/json" });
  res.end(JSON.stringify(value));
}
export function unique(params: URLSearchParams) {
  if (new Set(params.keys()).size !== params.size) throw new HttpError(400);
  return params;
}
export function get(params: URLSearchParams, key: string) {
  const value = params.get(key);
  if (!value) throw new HttpError(400);
  return value;
}
export async function read(req: IncomingMessage, limit: number, type: string) {
  if (Number(req.headers["content-length"]) > limit) throw new HttpError(413);
  const chunks: Buffer[] = [];
  let length = 0;
  for await (const chunk of req.iterator({ destroyOnReturn: false })) {
    length += chunk.length;
    if (length > limit) throw new HttpError(413);
    chunks.push(chunk);
  }
  if (
    req.headers["content-type"]?.split(";")[0]?.trim().toLowerCase() !== type ||
    req.headers["content-encoding"]
  )
    throw new HttpError(400);
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(Buffer.concat(chunks));
  } catch {
    throw new HttpError(400);
  }
}
export function parse(text: string) {
  try {
    return JSON.parse(text);
  } catch {
    throw new HttpError(400);
  }
}
export async function form(req: IncomingMessage) {
  return unique(new URLSearchParams(await read(req, 16384, "application/x-www-form-urlencoded")));
}

// JSON.parse keeps the last occurrence. Check decoded keys before using the
// parsed object, including escaped spellings and nested tool arguments.
export function checkKeys(text: string) {
  const stack: Set<string>[] = [];
  const tokens = /"(?:[^"\\]|\\.)*"|[{}[\]]/g;
  for (const m of text.matchAll(tokens)) {
    const token = m[0];
    if (token === "{" || token === "[") {
      if (stack.length >= 32) throw new HttpError(400);
      stack.push(new Set());
    } else if (token === "}" || token === "]") stack.pop();
    else {
      let at = m.index + token.length;
      while (/\s/.test(text[at] ?? "")) at++;
      if (text[at] !== ":") continue;
      const key: string = JSON.parse(token);
      const keys = stack.at(-1);
      if (!keys || keys.has(key) || ["__proto__", "constructor", "prototype"].includes(key))
        throw new HttpError(400);
      keys.add(key);
    }
  }
}
