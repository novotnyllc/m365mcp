import type { Env } from "./application.ts";
import { WorkerBroker } from "./worker.ts";

export { default } from "./worker.ts";

export class M365Broker extends WorkerBroker {
  constructor(ctx: DurableObjectState, env: Env) {
    super(ctx, env);
  }
}
