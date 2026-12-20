import type { WorkerEntrypoint } from "cloudflare:workers";

const work = (iterations: 1000000 | 384000000) => `
  let n = 1;
  for (let i = 0; i < ${iterations}; i++) n = Math.imul(n ^ (n >>> 16), 1664525) + 1013904223 | 0;
`;
export const calculation = work(384000000) + "return {data:n};";
export const positiveControl = work(1000000) + `
  if ((await read("mail.unread", {})).items.length !== 1) throw Error();
  return {data:n};
`;
interface Guest extends WorkerEntrypoint {
  run(read: () => Promise<string>): Promise<string>;
}

// Replay the exact application-generated modules and limits. The normal loader redacts RPC errors.
export async function cpu(loader: WorkerLoader, code: WorkerLoaderWorkerCode) {
  const { limits } = code;
  if (limits?.cpuMs !== 50 || limits.subRequests !== 10) throw Error();
  const guest = loader.load(code).getEntrypoint<Guest>(undefined, { limits });
  const start = Date.now();
  const call = guest.run(async () => { throw Error(); });
  let timer: ReturnType<typeof setTimeout> | undefined;
  let completed = false;
  let rejectedForCpu = false;
  try {
    const timeout = new Promise<never>((_, reject) => {
      timer = setTimeout(() => reject(Error()), 2500);
    });
    const output = await Promise.race([call, timeout]);
    completed = output === '{"data":963836711}';
  } catch (error) {
    rejectedForCpu = error instanceof Error && /\b(?:worker|script) exceeded (?:the )?CPU time limit\b/i.test(error.message);
  } finally {
    clearTimeout(timer);
    if (Symbol.dispose in call) {
      const dispose = call[Symbol.dispose];
      if (typeof dispose === "function") dispose.call(call);
    }
  }
  const elapsed = Date.now() - start;
  return {
    cpuEnforced: rejectedForCpu && elapsed >= 0 && elapsed < 2500,
    cpuCompleted: completed, nativeWall250: elapsed >= 250, nativeWall1000: elapsed >= 1000,
  };
}
