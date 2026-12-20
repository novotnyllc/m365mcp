import type { GraphGrant } from "@m365mcp/graph/src/transport.ts";

export function simulatedReads() {
  const calls: { at: number; signal?: AbortSignal }[] = [];
  const direct = async () => ({ items: [{ id: "fixture" }], complete: true });
  return {
    calls, direct,
    live(index: number, start: number) {
      const call = calls[index];
      return call?.signal && !call.signal.aborted && call.at >= start && call.at - start <= 200;
    },
    async read(_grant: GraphGrant, op: string, _args: unknown, _cursor?: string, signal?: AbortSignal) {
      calls.push({ at: Date.now(), signal });
      if (!signal || signal.aborted || op !== "mail.unread") throw Error();
      return direct();
    },
  };
}
