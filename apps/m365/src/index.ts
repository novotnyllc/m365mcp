import { DurableObject } from "cloudflare:workers";
import { createApplication, type Env } from "./application.ts";
import { guestModules } from "./guest-modules.ts";

export class M365Broker extends DurableObject<Env> {
  readonly #broker: ReturnType<typeof createApplication>;

  constructor(ctx: DurableObjectState, env: Env) {
    super(ctx, env);
    this.#broker = createApplication(ctx.storage, env, guestModules);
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
} satisfies ExportedHandler<{ BROKER: DurableObjectNamespace<M365Broker> }>;
