// Explicit opt-in entry point for synthetic qualification. The default Worker stays mail-only.
import { deploymentPolicy } from "./deployed-policy.ts";
import type { Env } from "./application.ts";
import { release } from "./release-selection.ts";
import { WorkerBroker } from "./worker.ts";

export { default } from "./worker.ts";

export class M365Broker extends WorkerBroker {
  constructor(ctx: DurableObjectState, env: Env) {
    super(ctx, env, release, deploymentPolicy(env.BROKER_POLICY));
  }
}
