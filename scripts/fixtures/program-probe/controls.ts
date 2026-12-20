import { boundedText, parseUniqueJSON } from "@m365mcp/broker/src/body.ts";

// The service binding may present a zero-length stream. Only EOF on the
// first read qualifies, even if Content-Length says zero.
export async function emptyBody(body: ReadableStream<Uint8Array> | null) {
  if (!body) return true;
  if (body.locked) return false;
  const deadline = Date.now() + 500;
  const reader = body.getReader();
  let timer: ReturnType<typeof setTimeout> | undefined;
  try {
    const expired = new Promise<false>(resolve => { timer = setTimeout(() => resolve(false), 500); });
    return await Promise.race([reader.read().then(chunk => chunk.done), expired]) && Date.now() < deadline;
  } catch {
    return false;
  } finally {
    clearTimeout(timer);
    void reader.cancel().catch(() => {});
  }
}

export function metadataURL(origin: unknown) {
  if (typeof origin !== "string" || origin.length > 261 ||
      !/^https:\/\/(?:[a-z0-9][a-z0-9-]*\.)+[a-z]{2,63}$/.test(origin) ||
      new URL(origin).origin !== origin) throw Error();
  return origin + "/.well-known/oauth-protected-resource/mcp";
}

export async function reachable(url: string) {
  const deadline = Date.now() + 2500;
  const signal = AbortSignal.timeout(2500);
  try {
    const response = await fetch(url, { method: "GET", redirect: "manual", signal });
    if (response.status !== 200 || response.redirected ||
        response.headers.get("content-type")?.split(";")[0] !== "application/json") {
      void response.body?.cancel().catch(() => {});
      return false;
    }
    const body = parseUniqueJSON(await boundedText(response, 8192));
    return !signal.aborted && Date.now() < deadline && !!body && typeof body === "object" &&
      Object.hasOwn(body, "resource") && Reflect.get(body, "resource") === new URL(url).origin + "/mcp";
  } catch {
    return false;
  }
}
