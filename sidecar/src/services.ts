import { createAnalysis } from "./analysis.ts";
import { installActions } from "./http/action-routes.ts";
import type { Runtime } from "./http/server.ts";

// Production readiness depends on both services. Launch suspension is enforced
// by the controller so it cannot change the public contract or grant format.
export function installServices(rt: Runtime, env: NodeJS.ProcessEnv, send = fetch) {
  if (!rt.c.M365_LISTENER_DIGEST) return;
  const analysis = createAnalysis(env, send);
  installActions(rt);
  rt.services.analysis = analysis;
}
