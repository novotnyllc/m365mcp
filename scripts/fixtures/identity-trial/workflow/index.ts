import { WorkflowEntrypoint, type WorkflowEvent, type WorkflowStep } from "cloudflare:workers";
import type Observer from "../participant/index.ts";
import type { Participant } from "../participant/index.ts";

const failed = { first: false, distinct: false, repeat: false };

export class IdentityTrial extends WorkflowEntrypoint<Participant & { OTHER: Service<Observer> }> {
  async run(event: WorkflowEvent<unknown>, step: WorkflowStep) {
    const { payload } = event;
    if (event.instanceId !== "identity-trial-once" || event.schedule ||
        (payload !== undefined && (!payload || Object.getPrototypeOf(payload) !== Object.prototype ||
          Reflect.ownKeys(payload).length))) return failed;
    try {
      return await step.do("Witness fixed sample read", {
        retries: { limit: 0, delay: "1 second" }, timeout: "30 seconds",
      }, async ({ attempt }) => {
        if (attempt !== 1) return failed;
        try {
          const { VERIFY, IDENTITY, OTHER } = this.env;
          async function witness() {
            const result = await VERIFY.fixtureRead(await IDENTITY.getToken());
            return result.identified === true && result.sampleRead === true;
          }
          const first = await witness();
          const distinct = await OTHER.witness() === true;
          const repeat = await witness();
          return { first, distinct, repeat };
        } catch {
          // Workflow failures and step results can persist. Keep credentials and errors out of both.
          return failed;
        }
      });
    } catch {
      return failed;
    }
  }
}
