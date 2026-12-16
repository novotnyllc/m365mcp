import { guid } from "./config.ts";

// Only project trusted fields. Even a request path can carry a transaction identifier.
export function log(
  { status, tid, oid }: { status: number; tid?: string; oid?: string },
  write: (line: string) => void = console.log,
) {
  const identity = guid.safeParse(tid).success && guid.safeParse(oid).success ? { tid, oid } : {};
  write(JSON.stringify({ status: Number.isInteger(status) ? status : 500, ...identity }));
}
