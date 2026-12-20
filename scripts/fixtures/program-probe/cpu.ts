import type { WorkerEntrypoint } from "cloudflare:workers";

export const calculation = `
  let n = 1;
  for (let i = 0; i < 64000000; i++) n = Math.imul(n ^ (n >>> 16), 1664525) + 1013904223 | 0;
  return {data:n};
`;
interface Guest extends WorkerEntrypoint {
  run(read: () => Promise<string>): Promise<string>;
}

// Replay the exact application-generated modules and limits. The normal loader redacts RPC errors.
export async function cpu(loader: WorkerLoader, code: WorkerLoaderWorkerCode) {
  const guest = loader.load(code).getEntrypoint<Guest>();
  const start = Date.now();
  const call = guest.run(async () => { throw Error(); });
  let timer: ReturnType<typeof setTimeout> | undefined;
  try {
    const timeout = new Promise<never>((_, reject) => {
      timer = setTimeout(() => reject(Error()), 2500);
    });
    const output = await Promise.race([call, timeout]);
    return { cpuEnforced: false, cpuCompleted: output === '{"data":2026468579}' };
  } catch (error) {
    const cpuEnforced = Date.now() - start < 2500 && error instanceof Error &&
      /\b(?:worker|script) exceeded (?:the )?CPU time limit\b/i.test(error.message);
    return { cpuEnforced, cpuCompleted: false };
  } finally {
    clearTimeout(timer);
    if (Symbol.dispose in call) {
      const dispose = call[Symbol.dispose];
      if (typeof dispose === "function") dispose.call(call);
    }
  }
}
