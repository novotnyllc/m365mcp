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
  if (req.headers["content-type"]?.split(";")[0]?.trim().toLowerCase() !== type || req.headers["content-encoding"])
    throw new HttpError(400);
  return Buffer.concat(chunks).toString("utf8");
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
