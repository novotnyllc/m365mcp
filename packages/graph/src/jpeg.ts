import { GraphError } from "./mail.ts";

function requireJpeg(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("provider_error");
}

// Recognize a small, single-scan baseline JPEG container. This does not decode
// entropy-coded image data or establish that the returned bytes are safe to render.
export function validateJpeg(bytes: Uint8Array) {
  requireJpeg(bytes.length <= 10_000 && bytes[0] === 0xff && bytes[1] === 0xd8);
  const quant = new Set<number>();
  const huffman = new Set<number>();
  const components = new Map<number, number>();
  let blocks = 0;
  let pos = 2;
  function octet() {
    const value = bytes[pos++];
    requireJpeg(value !== undefined);
    return value;
  }
  const word = () => octet() * 256 + octet();
  while (pos < bytes.length) {
    requireJpeg(octet() === 0xff);
    const marker = octet();
    const length = word();
    const end = pos + length - 2;
    requireJpeg(end > pos && end <= bytes.length);
    if (marker === 0xe0) {
      // Only the fixed JFIF header is allowed. Reject thumbnails, comments,
      // Exif, ICC profiles and all other application payloads.
      requireJpeg(pos === 6 && end === 20 && [74, 70, 73, 70, 0, 1].every(n => octet() === n) &&
        octet() <= 2 && octet() <= 2 && word() > 0 && word() > 0 && word() === 0);
    } else if (marker === 0xdb) {
      while (pos < end) {
        const id = octet();
        requireJpeg(id < 4 && !quant.has(id) && pos + 64 <= end);
        for (let i = 0; i < 64; i++) requireJpeg(octet() > 0);
        quant.add(id);
      }
    } else if (marker === 0xc4) {
      while (pos < end) {
        const id = octet();
        requireJpeg([0, 1, 16, 17].includes(id) && !huffman.has(id) && pos + 16 <= end);
        let count = 0;
        let available = 1;
        for (let i = 0; i < 16; i++) {
          const used = octet();
          available = 2 * available - used;
          requireJpeg(available > 0);
          count += used;
        }
        requireJpeg(count > 0 && pos + count <= end);
        const symbols = new Set<number>();
        for (let i = 0; i < count; i++) {
          const symbol = octet();
          const width = symbol & 15;
          requireJpeg(!symbols.has(symbol) && (id < 16 ? symbol <= 11 :
            symbol === 0 || symbol === 240 || width >= 1 && width <= 10));
          symbols.add(symbol);
        }
        huffman.add(id);
      }
    } else if (marker === 0xc0) {
      requireJpeg(!components.size && octet() === 8);
      const height = word(), width = word(), count = octet();
      requireJpeg(width > 0 && width <= 1024 && height > 0 && height <= 1024 && (count === 1 || count === 3));
      let horizontal = 1, vertical = 1, units = 0;
      for (let i = 0; i < count; i++) {
        const id = octet(), sampling = octet(), table = octet();
        requireJpeg(id === i + 1 && (sampling === 0x11 || i === 0 && count === 3 &&
          [0x12, 0x21, 0x22].includes(sampling)));
        horizontal = Math.max(horizontal, sampling >> 4);
        vertical = Math.max(vertical, sampling & 15);
        units += (sampling >> 4) * (sampling & 15);
        components.set(id, table);
      }
      blocks = Math.ceil(width / (8 * horizontal)) * Math.ceil(height / (8 * vertical)) * units;
    } else if (marker === 0xda) {
      requireJpeg(components.size && octet() === components.size);
      for (const [id, table] of components) {
        requireJpeg(quant.has(table) && octet() === id);
        const coding = octet();
        requireJpeg(huffman.has(coding >> 4) && huffman.has(16 + (coding & 15)));
      }
      requireJpeg(octet() === 0 && octet() === 63 && octet() === 0 && pos === end);
      let scan = 0;
      while (pos < bytes.length - 2) {
        if (octet() === 0xff) requireJpeg(octet() === 0);
        scan++;
      }
      // Every 8x8 block needs at least one DC and one AC code bit.
      requireJpeg(scan * 8 >= blocks * 2 && word() === 0xffd9 && pos === bytes.length);
      return;
    } else {
      throw new GraphError("provider_error");
    }
    requireJpeg(pos === end);
  }
  throw new GraphError("provider_error");
}
