import { createHash } from "node:crypto";
import {
  allowance,
  audience,
  client,
  mac,
  planDigest,
  planSchema,
  projections,
  secret,
  timeout,
  validateResult,
  type Binding,
  type Reply,
} from "./analysis-wire.ts";
import type { DispatchServices } from "./dispatch.ts";
import { HttpError } from "./http/request.ts";

function status({ status }: Reply) {
  if (status === "conflict") throw new HttpError(400);
  if (status === "pending" || status === "closed") return { status };
  return {
    status: status === "quota" || status === "configuration" ? status : "unavailable",
    message: "Analysis unavailable. Try a direct lookup for one approved operation.",
  };
}

export function createAnalysis(
  env: NodeJS.ProcessEnv = process.env,
  send = fetch,
): NonNullable<DispatchServices["analysis"]> {
  const origin = audience(env.ANALYSIS_CONTROLLER_URL);
  const key = secret(env.ANALYSIS_SIGNING_KEY);
  const post = client(origin, key, send);
  return async (context, input) => {
    const deadline = context.deadline ?? Date.now() + timeout;
    const signal = AbortSignal.any([context.signal, AbortSignal.timeout(timeout)]);
    const { program, revision, shape, from, days } = input;
    const parsed = planSchema.safeParse({
      program,
      revision,
      shape,
      from,
      days,
      reads: input.reads.map((r) => r.operation),
    });
    if (!parsed.success || input.reads.some((r) => Object.keys(r.arguments).length)) throw new HttpError(400);
    const plan = parsed.data;
    // A grant pk is server-random. Rotating the transport key cannot reset a
    // caller's idempotency history or per-grant/tenant accounting.
    const pk = Buffer.from(context.session.pk);
    const bound: Binding = {
      run: mac(pk, "run", input.requestId).slice(0, 32),
      grant: mac(pk, "grant").slice(0, 32),
      tenant: createHash("sha256")
        .update("analysis-tenant:" + context.session.tid.toLowerCase())
        .digest("hex")
        .slice(0, 32),
      digest: planDigest(key, plan),
      deadline,
      seconds: allowance,
    };
    const unavailable = () => status({ status: "unavailable" });
    await context.fresh();
    signal.throwIfAborted();
    const admission = await post("reserve", bound, signal).catch(() => undefined);
    if (!admission) return unavailable();
    if (admission.status !== "reserved") return status(admission);
    let submitted = false;
    try {
      context.progress("fetching");
      const inputs: Record<string, unknown> = {};
      const coverage = [];
      for (let i = 0; i < plan.reads.length; i++) {
        signal.throwIfAborted();
        const alias = "input" + (i + 1);
        const { rows, more } = await context.snapshot(i);
        inputs[alias] = rows;
        coverage.push({ alias, rows: rows.length, more, fetchedAt: new Date().toISOString() });
      }
      const payload = { ...bound, plan, inputs: projections(plan, inputs) };
      await context.fresh();
      signal.throwIfAborted();
      context.progress("analyzing");
      submitted = true;
      const launched = await post("launch", payload, signal).catch(() => undefined);
      if (!launched) return unavailable();
      if (launched.status !== "complete") return status(launched);
      const result = validateResult(plan, launched.result);
      await context.fresh();
      signal.throwIfAborted();
      return { ...result, from, days, coverage, truncated: coverage.some((c) => c.more) };
    } finally {
      context.progress("cleaning up");
      // On lost launch acknowledgment only the controller knows whether a
      // sandbox exists. Never resubmit. A lost cancellation expires on its own.
      if (!submitted && deadline > Date.now())
        await post("cancel", bound, AbortSignal.timeout(1000)).catch(() => {});
    }
  };
}
