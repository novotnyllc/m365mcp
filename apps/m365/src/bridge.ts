import { Buffer } from "node:buffer";
import { z } from "zod";
import { parseUniqueJSON } from "@m365mcp/broker/src/body.ts";
import type { Grant } from "@m365mcp/broker/src/oauth.ts";
import { graphRequest } from "@m365mcp/graph/src/transport.ts";

export const program = z.strictObject({
  code: z.string().min(1).max(8192).refine(code =>
    code.isWellFormed() && /\S/.test(code) && !/\b(?:import|export)\b/.test(code) && Buffer.byteLength(code) <= 8192),
});
const output = z.strictObject({ data: z.unknown() });

function decode(value: unknown, limit: number) {
  if (typeof value !== "string" || value.length > limit || Buffer.byteLength(value) > limit) throw Error();
  return parseUniqueJSON(value);
}

export function bridge(grant: Grant, controller: AbortController, deadline: number) {
  const { signal } = controller;
  let calls = 0, active = 0, bytes = 0;
  function recheck() {
    if (signal.aborted || Date.now() >= deadline) throw Error();
    grant.recheck();
  }
  return {
    recheck,
    async read(value: unknown) {
      try {
        recheck();
        if (++calls > 8 || active >= 2) throw Error();
        active++;
        const response = await graphRequest(grant, decode(value, 4096), signal, { readOnly: true });
        active--;
        recheck();
        if (response.download) throw Error();
        const json = JSON.stringify(response);
        bytes += Buffer.byteLength(json);
        if (bytes > 131072) throw Error();
        return json;
      } catch {
        controller.abort();
        throw Error();
      }
    },
    result(value: unknown) {
      recheck();
      if (active) throw Error();
      const result = output.parse(decode(value, 12288));
      if (!Object.hasOwn(result, "data")) throw Error();
      return result;
    },
  };
}
