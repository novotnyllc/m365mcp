import { crc32, inflateRawSync } from "node:zlib";
import { zipSync } from "fflate";
import { GraphError } from "./mail.ts";

export const documentByteLimit = 1_048_576;
export type Parts = Map<string, Uint8Array>;

export function requirePart(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("provider_error");
}

export function bounded(ok: boolean) {
  if (!ok) throw new GraphError("too_large");
}

// Do not pass untrusted sizes to an allocator. The inflater produces bounded
// chunks and must finish exactly at the declared boundary, even on Workers.
function inflate(data: Uint8Array, size: number) {
  const result: unknown = inflateRawSync(data, { info: true, maxOutputLength: Math.max(1, size) });
  requirePart(result && typeof result === "object" && "buffer" in result && result.buffer instanceof Uint8Array &&
    "engine" in result && result.engine && typeof result.engine === "object" &&
    "bytesWritten" in result.engine && result.engine.bytesWritten === data.length);
  return result.buffer;
}

// A single, contiguous ZIP32 archive. Check both directories, descriptors,
// names and CRCs. No encryption, links, ZIP64, comments or alternate names.
export function unpack(bytes: Uint8Array): Parts {
  bounded(bytes.length <= documentByteLimit);
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const short = (p: number) => view.getUint16(p, true);
  const long = (p: number) => view.getUint32(p, true);
  const end = bytes.length - 22;
  requirePart(end >= 0 && long(end) === 0x06054b50 && !long(end + 4) && !short(end + 20));
  const count = short(end + 10);
  const start = long(end + 16);
  requirePart(count && count === short(end + 8) && start + long(end + 12) === end);
  bounded(count <= 128);
  const parts: Parts = new Map();
  const names = new Set<string>();
  let local = 0, central = start, total = 0;
  for (let i = 0; i < count; i++) {
    requirePart(central + 46 <= end && long(central) === 0x02014b50 &&
      local + 30 <= start && long(local) === 0x04034b50 && long(central + 42) === local);
    const flags = short(central + 8), method = short(central + 10);
    const crc = long(central + 16), compressed = long(central + 20), size = long(central + 24);
    const length = short(central + 28);
    const extra = short(local + 28);
    requirePart(!(flags & ~0x080e) && flags === short(local + 6) && (method === 8 || method === 0) &&
      method === short(local + 8) && !short(central + 30) && !long(central + 32) &&
      !(long(central + 38) & 0x40000010) && (short(central + 40) & 0xf000) !== 0xa000 &&
      length === short(local + 26) && length > 0 && length <= 240);
    // Office may reserve padding for later part growth in the local record.
    const padding = local + 30 + length;
    requirePart(!extra || (extra >= 8 && short(padding) === 0xa220 && short(padding + 2) === extra - 4));
    const name = String.fromCharCode(...bytes.subarray(central + 46, central + 46 + length));
    requirePart(name === String.fromCharCode(...bytes.subarray(local + 30, padding)) &&
      (name === "[Content_Types].xml" || /^(?:[A-Za-z0-9_-]+\/)*(?:[A-Za-z0-9_-]+(?:\.xml)?)?\.[A-Za-z0-9]+$/.test(name)) &&
      !names.has(name.toLowerCase()));
    names.add(name.toLowerCase());
    total += size;
    bounded(size <= 1_048_576 && total <= 4_194_304 && size <= 128 * compressed);
    const begin = padding + extra, after = begin + compressed;
    requirePart(after <= start);
    const descriptor = (flags & 8) !== 0;
    const sizes = descriptor ? after + 4 : local + 14;
    if (descriptor) requirePart(long(after) === 0x08074b50 && !long(local + 14) &&
      !long(local + 18) && !long(local + 22));
    requirePart(long(sizes) === crc && long(sizes + 4) === compressed && long(sizes + 8) === size);
    const data = bytes.subarray(begin, after);
    const uncompressed = method === 8 ? inflate(data, size) : data;
    requirePart(uncompressed.length === size && crc32(uncompressed) === crc);
    parts.set(name, uncompressed);
    local = after + (descriptor ? 16 : 0);
    central += 46 + length;
  }
  requirePart(local === start && central === end);
  return parts;
}

export function pack(parts: Parts) {
  const bytes = zipSync(Object.fromEntries(parts), { level: 4, mtime: new Date(2000, 0, 1) });
  bounded(bytes.length <= documentByteLimit);
  return bytes;
}
