import { DurableObject } from "cloudflare:workers";
import { createApplication, type Env } from "./application.ts";
import { guestModules } from "./guest-modules.ts";
import type { Registration } from "./registration.ts";

export class WorkerBroker extends DurableObject<Env> {
  readonly #broker: ReturnType<typeof createApplication>;

  constructor(ctx: DurableObjectState, env: Env, selected?: Registration, expandedPolicy?: string) {
    super(ctx, env);
    this.#broker = createApplication(ctx.storage, env, guestModules, selected, expandedPolicy);
  }

  fetch(request: Request) {
    return this.#broker.fetch(request);
  }

  alarm() {
    return this.#broker.alarm();
  }
}

export default {
  fetch(request, env) {
    return env.BROKER.getByName("authority").fetch(request);
  },
} satisfies ExportedHandler<{ BROKER: DurableObjectNamespace<WorkerBroker> }>;
