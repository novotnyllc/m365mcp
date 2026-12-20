import { Buffer } from "node:buffer";
import { z } from "zod";
import { parseUniqueJSON } from "@m365mcp/broker/src/body.ts";
import { GraphError, object, operations } from "@m365mcp/graph/src/mail.ts";
import { programAccess, programReadName } from "./program-policy.ts";
import type { GraphGrant, MailReader } from "@m365mcp/graph/src/transport.ts";

const id = z.string().min(1).max(128);
const args = z.custom<Record<string, unknown>>(object);
const read = z.strictObject({ op: id, args, cursor: z.string().regex(/^[A-Za-z0-9_-]{22,128}$/).optional() });
const output = z.strictObject({
  data: z.unknown(),
  proposal: z.strictObject({ op: id, args, intentId: id }).optional(),
});
export const program = z.strictObject({
  // Reject module keywords even inside comments and strings. Built-in modules can exist without Node compatibility.
  rev: id, code: z.string().min(1).max(8192).refine(code =>
    code.isWellFormed() && /\S/.test(code) && !/\b(?:import|export)\b/.test(code) && Buffer.byteLength(code) <= 8192),
  reads: z.array(id).min(1).max(8).refine(ids =>
    new Set(ids).size === ids.length && ids.every(programReadName)),
});

function decode(value: unknown, limit: number) {
  if (typeof value !== "string") throw new GraphError("invalid_arguments");
  if (value.length > limit || Buffer.byteLength(value) > limit) throw new GraphError("too_large");
  return parseUniqueJSON(value);
}

export function bridge(grant: GraphGrant, mail: Pick<MailReader, "read" | "pageExpiry">, reads: string[],
  controller: AbortController, deadline: number, access = programAccess()) {
  const { signal } = controller;
  const pending = new Set<string>();
  let calls = 0, attempts = 0, active = 0, bytes = 0;
  let complete = true;
  let expiresAt = Infinity;
  // An alternative producer may keep the operation eligible when the issuer
  // of a particular reference is revoked. Pin the effective read set as well.
  const direct = access(grant).direct;

  function recheck() {
    if (signal.aborted || Date.now() >= Math.min(deadline, expiresAt)) throw new GraphError("unavailable");
    grant.recheck();
    const allowed = access(grant);
    if (Array.from(direct).some(id => !allowed.direct.has(id)) || !reads.every(op => allowed.has(op))) throw new GraphError("unavailable");
  }

  // Count transport retries independently and check after any token renewal, before fetch.
  const scoped = (authority: string): GraphGrant => ({
    ...grant, recheck, rights: grant.rights.filter(right => direct.has(right.id)),
    dispatch(id, prepare) {
      recheck();
      if (id !== authority) throw new GraphError("unavailable");
      if (++attempts > 8) throw new GraphError("throttled");
      return grant.dispatch(id, bearer => {
        recheck();
        const start = prepare(bearer);
        return () => {
          recheck();
          return start();
        };
      });
    },
  });

  return {
    recheck,
    async read(value: unknown) {
      try {
        recheck();
        if (++calls > 8 || active >= 2) throw new GraphError("throttled");
        const { op, args, cursor } = read.parse(decode(value, 4096));
        if (!reads.includes(op)) throw new GraphError("unavailable");
        active++;
        const authority = operations.find(action => action.op === op)?.right ?? op;
        const page = await mail.read(scoped(authority), op, args, cursor, signal, expiresAt);
        expiresAt = Math.min(expiresAt, mail.pageExpiry(page));
        active--;
        recheck();
        const json = JSON.stringify(page);
        bytes += Buffer.byteLength(json);
        if (bytes > 131072) throw new GraphError("too_large");
        // A complete response to a range request can still be a partial file.
        if (page.items.some(item => item.truncated === true ||
          (op === "files.textRange" &&
            (item.offset !== 0 || args.length !== item.total)))) complete = false;
        if (cursor && !pending.delete(cursor)) complete = false;
        if (page.cursor) pending.add(page.cursor);
        else if (!page.complete) complete = false;
        return json;
      } catch {
        controller.abort();
        throw new GraphError("unavailable");
      }
    },
    result(value: unknown) {
      recheck();
      if (active) throw new GraphError("unavailable");
      const result = output.parse(decode(value, 12288));
      if (result.proposal && !reads.every(op => operations.some(action => action.op === op))) throw new GraphError("unavailable");
      if (!Object.hasOwn(result, "data")) throw new GraphError("invalid_arguments");
      return { ...result, coverage: { calls, complete: calls > 0 && complete && pending.size === 0 } };
    },
  };
}
