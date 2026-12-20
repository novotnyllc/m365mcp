import { WorkflowEntrypoint, type WorkflowEvent, type WorkflowStep } from "cloudflare:workers";
import { boundedText, parseUniqueJSON } from "@m365mcp/broker/src/body.ts";

type Env = { TARGET: Fetcher; SINGLE_USE: string };
const fields = [
  "disabled", "first", "second", "cancellation", "deadline", "appRejectedEarly",
  "cpuEnforced", "cpuCompleted", "nativeWall250", "nativeWall1000", "control", "recovery", "attempts", "reads",
];
const failed = { status: 0 };

export class ProbeCaller extends WorkflowEntrypoint<Env> {
  async run(event: WorkflowEvent<unknown>, step: WorkflowStep) {
    const { payload } = event;
    if (event.instanceId !== "program-probe-once" || event.schedule ||
        (payload !== undefined && (!payload || Object.getPrototypeOf(payload) !== Object.prototype ||
          Reflect.ownKeys(payload).length))) return failed;
    try {
      return await step.do("Run fixed probe", {
        retries: { limit: 0, delay: "1 second" }, timeout: "45 seconds",
      }, async ({ attempt }) => {
        try {
          const { TARGET, SINGLE_USE } = this.env;
          if (attempt !== 1 || typeof SINGLE_USE !== "string" || !/^[a-f0-9]{64}$/.test(SINGLE_USE)) return failed;
          const response = await TARGET.fetch("https://fixture.invalid/probe", {
            method: "POST", redirect: "error", signal: AbortSignal.timeout(34000),
            headers: { Authorization: "Bearer " + SINGLE_USE },
          });
          const { status } = response;
          if (status !== 200) return [404, 409, 503].includes(status) ? { status } : failed;
          if (response.redirected || response.headers.get("content-type") !== "application/json") return failed;
          const data = parseUniqueJSON(await boundedText(response, 512));
          if (!data || typeof data !== "object" || Array.isArray(data) || Object.keys(data).length !== fields.length ||
              fields.some(key => !Object.hasOwn(data, key) || typeof Reflect.get(data, key) !== "boolean")) return failed;
          return { status, ...data };
        } catch {
          // A thrown transport error could otherwise be retained in the Workflow step history.
          return failed;
        }
      });
    } catch {
      return failed;
    }
  }
}
