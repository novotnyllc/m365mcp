export const calculation = `
  let n = 1;
  for (let i = 0; i < 64000000; i++) n = Math.imul(n ^ (n >>> 16), 1664525) + 1013904223 | 0;
`;

// The application intentionally redacts runtime errors. Require an independent CPU-specific native failure.
export async function cpu(loader: WorkerLoader) {
  const worker = loader.load({
    compatibilityDate: "2026-12-17",
    compatibilityFlags: ["no_nodejs_compat", "no_nodejs_compat_v2", "disallow_importable_env"],
    globalOutbound: null, env: {}, limits: { cpuMs: 50, subRequests: 10 },
    mainModule: "cpu.js",
    modules: { "cpu.js": `export default {fetch() { ${calculation} return new Response(String(n)); }}` },
  });
  try {
    const response = await worker.getEntrypoint().fetch("https://cpu.invalid/", { signal: AbortSignal.timeout(2500) });
    return { cpuEnforced: false, cpuCompleted: response.ok && await response.text() === "2026468579" };
  } catch (error) {
    const cpuEnforced = error instanceof Error && /\b(?:worker|script) exceeded (?:the )?CPU time limit\b/i.test(error.message);
    return { cpuEnforced, cpuCompleted: false };
  }
}
