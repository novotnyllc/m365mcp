import { HttpError } from "./request.ts";

// The backing store can outlive the HTTP request. Never release its late
// result or continue to dispatch on behalf of a disconnected client.
export async function within<T>(signal: AbortSignal, work: Promise<T>) {
  const expired = () => new HttpError(503);
  let abort: () => void;
  const stopped = new Promise<never>((_, reject) => {
    abort = () => reject(expired());
    if (signal.aborted) abort();
    else signal.addEventListener("abort", abort, { once: true });
  });
  try {
    const result = await Promise.race([stopped, work]);
    if (signal.aborted) throw expired();
    return result;
  } finally {
    signal.removeEventListener("abort", abort!);
  }
}
