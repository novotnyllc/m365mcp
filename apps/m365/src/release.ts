// Explicit opt-in entry point. Keep catalog and schema evaluation out of isolate startup.
import { DurableObject } from "cloudflare:workers";
import type { Env } from "./application.ts";
import type { createReleaseApplication } from "./release-application.ts";

export class M365Broker extends DurableObject<Env> {
  readonly #ready: Promise<ReturnType<typeof createReleaseApplication>>;

  constructor(ctx: DurableObjectState, env: Env) {
    super(ctx, env);
    // Bundled locally. A failed import or validation resets this object before
    // any request or alarm can use it. Only the module is shared across objects.
    this.#ready = ctx.blockConcurrencyWhile(async () => {
      const { createReleaseApplication } = await import("./release-application.ts");
      return createReleaseApplication(ctx.storage, env);
    });
  }

  async fetch(request: Request) {
    return (await this.#ready).fetch(request);
  }

  async alarm() {
    return (await this.#ready).alarm();
  }
}

export default {
  fetch(request, env) {
    return env.BROKER.getByName("authority").fetch(request);
  },
} satisfies ExportedHandler<{ BROKER: DurableObjectNamespace<M365Broker> }>;
