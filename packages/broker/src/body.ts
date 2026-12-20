export async function boundedText(message: Request | Response, limit: number): Promise<string> {
  const { body, headers } = message;
  if (!body) throw Error("Missing body");
  if (Number(headers.get("Content-Length")) > limit) {
    void body.cancel().catch(() => {});
    throw Error("Body too large");
  }
  const bytes = new Uint8Array(limit);
  const reader = body.getReader();
  let size = 0;
  let expired = false;
  const timeout = setTimeout(() => {
    expired = true;
    void reader.cancel().catch(() => {});
  }, 10_000);
  try {
    for (;;) {
      const { value, done } = await reader.read();
      if (expired) throw Error("Body timeout");
      if (done) break;
      // Each nonterminal read must spend at least one byte of the budget.
      // An endless sequence of immediately resolved empty reads can starve timers.
      if (!value.byteLength) throw Error("Empty body chunk");
      if (size + value.byteLength > limit) throw Error("Body too large");
      bytes.set(value, size);
      size += value.byteLength;
    }
    return new TextDecoder("utf-8", { fatal: true, ignoreBOM: true }).decode(bytes.subarray(0, size));
  } finally {
    clearTimeout(timeout);
    if (!expired) void reader.cancel().catch(() => {});
  }
}

export function parseUniqueJSON(text: string): unknown {
  // JSON.parse collapses duplicate keys. Every colon outside a string must survive as an object member.
  let members = 0;
  let quoted = false;
  let depth = 0;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (c === '"') quoted = !quoted;
    else if (quoted) {
      if (c === "\\") i++;
    } else if (c === ":") members++;
    else if (c === "[" || c === "{") {
      if (++depth > 64) throw Error("JSON too deep");
    } else if (c === "]" || c === "}") depth--;
  }
  const result: unknown = JSON.parse(text, (_, value: unknown) => {
    if (typeof value === "number" && !Number.isFinite(value)) throw Error("Non-finite number");
    if (value && typeof value === "object" && !Array.isArray(value)) members -= Object.keys(value).length;
    return value;
  });
  if (members !== 0) throw Error("Duplicate key");
  return result;
}
