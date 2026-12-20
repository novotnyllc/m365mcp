import { GraphError } from "./mail.ts";
import { backoff } from "./transport.ts";

export function request(url: URL, bearer: string, controller: AbortController, method: "GET" | "POST" | "PATCH", body?: string) {
  const headers = new Headers({ Authorization: "Bearer " + bearer, Accept: "application/json" });
  if (body !== undefined) headers.set("Content-Type", "application/json");
  const wire = method !== "GET" ? { method, body } : { method };
  return new Request(url, { ...wire, headers,
    redirect: "manual", signal: AbortSignal.any([controller.signal, AbortSignal.timeout(12_000)]) });
}

export async function once(request: Request, throttle: (wait: number) => void) {
  try {
    const response = await fetch(request);
    if (response.status === 429 || response.status === 503) throttle(backoff(response.headers.get("Retry-After"), 0));
    return response;
  } catch {
    throw new GraphError("provider_error");
  }
}
