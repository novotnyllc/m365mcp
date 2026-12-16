import { randomBytes } from "node:crypto";
import { setTimeout as wait } from "node:timers/promises";
import { z } from "zod";
import { audience, client, secret } from "../../sidecar/src/analysis-wire.ts";
import { azure } from "./azure.ts";
import { controller } from "./controller.ts";
import { launchLimit } from "../../sidecar/src/analysis-cost.ts";
import { server } from "./http.ts";
import { Ledger } from "./ledger.ts";
import { cosmos } from "./store.ts";

export async function start(args: string[], env: NodeJS.ProcessEnv) {
  const origin = audience(env.ANALYSIS_CONTROLLER_URL);
  const cleanupKey = secret(env.ANALYSIS_RECONCILE_KEY);
  if (args.length === 1 && args[0] === "cleanup") {
    // Wake the scaled-to-zero controller before starting the signed request's freshness window.
    const warmup = AbortSignal.timeout(60_000);
    for (;;) {
      const response = await fetch(origin + "/healthz", { redirect: "error", signal: warmup });
      await response.body?.cancel();
      if (response.status === 200) break;
      if (![502, 503, 504].includes(response.status)) throw Error();
      await wait(2_000, undefined, { signal: warmup });
    }
    const request = { nonce: randomBytes(16).toString("hex"), deadline: Date.now() + 35_000 };
    const result = await client(origin, cleanupKey)("reconcile", request, AbortSignal.timeout(35_000));
    if (result.status !== "reconciled") throw Error();
    return;
  }
  const command = args[0];
  if (args.length > 1 || (command !== undefined && command !== "pause" && command !== "resume"))
    throw Error();
  const key = secret(env.ANALYSIS_SIGNING_KEY);
  const config = z
    .object({
      AZURE_CLIENT_ID: z.guid(),
      ANALYSIS_ENABLED: z.enum(["true", "false"]),
      ANALYSIS_HEADROOM_CENTS: z.string().regex(/^[1-5]\d{2}$/),
      ANALYSIS_MONTHLY_LIMIT: z.string().regex(/^[1-9]\d{0,3}$/),
      COSMOS_ENDPOINT: z.string().regex(/^https:\/\/[a-z0-9-]+\.documents\.azure\.com(?::443)?\/?$/),
      COSMOS_DATABASE: z.string().regex(/^[a-zA-Z0-9_-]+$/),
      SANDBOX_ENDPOINT: z.literal("https://management.eastus2.azuredevcompute.io"),
      SANDBOX_GROUP: z.string().min(1),
      SANDBOX_DISK_IMAGE: z.string().min(1),
      SANDBOX_RUNNER_IMAGE: z.string().regex(/^ghcr\.io\/novotnyllc\/m365mcp-runner@sha256:[0-9a-f]{64}$/),
    })
    .parse(env);
  const db = cosmos(config.COSMOS_ENDPOINT, config.COSMOS_DATABASE, config.AZURE_CLIENT_ID);
  const cents = Number(config.ANALYSIS_HEADROOM_CENTS);
  const ledger = new Ledger(db, Number(config.ANALYSIS_MONTHLY_LIMIT), cents);
  if (command === "pause") {
    await ledger.pause(AbortSignal.timeout(15_000));
    console.log("Analysis paused");
    return;
  }
  const enabled = config.ANALYSIS_ENABLED === "true";
  if (key.equals(cleanupKey) || (enabled && !launchLimit(cents))) throw Error();
  const sandbox = azure({
    endpoint: config.SANDBOX_ENDPOINT,
    group: config.SANDBOX_GROUP,
    diskImage: config.SANDBOX_DISK_IMAGE,
    runnerImage: config.SANDBOX_RUNNER_IMAGE,
    clientId: config.AZURE_CLIENT_ID,
  });
  if (command === "resume") {
    if (!enabled) throw Error();
    const signal = AbortSignal.timeout(15_000);
    await ledger.resume(signal, async () => (await sandbox.inventory(signal)).length === 0);
    console.log("Analysis resumed");
    return;
  }
  const handler = controller({ origin, key, cleanupKey, enabled }, ledger, sandbox);
  server(handler).listen(8080, "0.0.0.0");
}
if (import.meta.main)
  start(process.argv.slice(2), process.env).catch(() => {
    console.error("Analysis controller unavailable");
    process.exitCode = 1;
  });
