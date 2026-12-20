import { z } from "zod";

// Strict ASCII name for an exact lookup under the owned business root. No separators, no edge spaces or dots, no case aliases.
export const rootName = z.string().min(1).max(128).regex(/^[A-Za-z0-9 ._-]+$/)
  .refine(value => !/^[ .]/.test(value) && !/[ .]$/.test(value), "edge spaces or dots are not allowed");

// Percent-encodes one validated name for a single root:/{name} path segment.
export function rootNameSegment(value: unknown) {
  const parsed = rootName.safeParse(value);
  return parsed.success ? encodeURIComponent(parsed.data) : undefined;
}

// Exact equality only, so a response name that differs in case or spacing never matches.
export function exactRootName(row: { name?: unknown }, requested: string) {
  return typeof row.name === "string" && rootName.safeParse(requested).success && row.name === requested;
}
