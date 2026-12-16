import { createAnalysis } from "./analysis.ts";
import type { Runtime } from "./http/server.ts";

// Validate controller settings even during a temporary pause.
export function installServices(rt: Runtime, env: NodeJS.ProcessEnv, send = fetch) {
  if (!rt.c.M365_LISTENER_DIGEST) return;
  const analysis = createAnalysis(env, send);
  rt.services.analysis = analysis;
}
