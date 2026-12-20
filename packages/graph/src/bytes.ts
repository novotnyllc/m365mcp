import { GraphError } from "./mail.ts";
import { documentByteLimit, documentMime } from "./documents.ts";
import type { FileStamp } from "./file-evidence.ts";

type Bounds = { accept: readonly string[]; limit: number; length?: number; range?: string };

function invalid(): never {
  throw new GraphError("provider_error");
}

export async function readBytes(response: Response, bounds: Bounds, signal: AbortSignal, recheck: () => void) {
  const { body, headers } = response;
  if (!body) invalid();
  const reader = body.getReader();
  const stop = () => { void reader.cancel().catch(() => {}); };
  signal.addEventListener("abort", stop, { once: true });
  let complete = false;
  try {
    const lengthHeader = headers.get("content-length");
    const encoding = headers.get("content-encoding");
    const [mime = "", ...params] = (headers.get("content-type") ?? "").toLowerCase().split(";").map(s => s.trim());
    if (response.redirected || response.status !== (bounds.range ? 206 : 200) ||
      headers.get("content-range") !== (bounds.range ?? null) ||
      (encoding !== null && encoding !== "identity") || !bounds.accept.includes(mime) ||
      params.length && (!mime.startsWith("text/") || params.length !== 1 || !/^charset=(?:utf-8|"utf-8")$/.test(params[0] ?? ""))) invalid();
    if (lengthHeader !== null && !/^[1-9]\d{0,15}$/.test(lengthHeader)) invalid();
    const expected = bounds.length ?? (lengthHeader === null ? undefined : Number(lengthHeader));
    if (expected !== undefined && (!Number.isSafeInteger(expected) || expected < 1)) invalid();
    if (bounds.limit > 1_048_576 || (expected ?? 0) > bounds.limit || Number(lengthHeader) > bounds.limit) {
      throw new GraphError("too_large");
    }
    if (lengthHeader !== null && Number(lengthHeader) !== expected) invalid();
    const bytes = new Uint8Array(expected ?? bounds.limit);
    let offset = 0;
    for (let chunks = 0; ; chunks++) {
      signal.throwIfAborted();
      recheck();
      const part = await reader.read().catch(invalid);
      signal.throwIfAborted();
      if (part.done) break;
      if (chunks >= 8192 || offset + part.value.byteLength > bytes.length) throw new GraphError("too_large");
      bytes.set(part.value, offset);
      offset += part.value.byteLength;
    }
    if (!offset || expected !== undefined && expected !== offset) invalid();
    recheck();
    complete = true;
    return bytes.subarray(0, offset);
  } finally {
    signal.removeEventListener("abort", stop);
    if (!complete) stop();
    reader.releaseLock();
  }
}

export function readFileBytes(response: Response, stamp: FileStamp, signal: AbortSignal, recheck: () => void) {
  const mime = stamp.kind === "text" ? "text/plain" : documentMime[stamp.kind];
  return readBytes(response, { accept: [mime], length: stamp.size, limit: documentByteLimit }, signal, recheck);
}
