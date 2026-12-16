import { randomBytes } from "node:crypto";
import { z } from "zod";
import { audience, client, secret } from "../../sidecar/src/analysis-wire.ts";
import { azure } from "./azure.ts";
import { controller } from "./controller.ts";
import { server } from "./http.ts";
import { Ledger } from "./ledger.ts";
import { cosmos } from "./store.ts";

async function start() {
  const env = process.env;
  const origin = audience(env.ANALYSIS_CONTROLLER_URL);
  const cleanupKey = secret(env.ANALYSIS_RECONCILE_KEY);
  if (process.argv.length === 3 && process.argv[2] === "cleanup") {
    const request = { nonce: randomBytes(16).toString("hex"), deadline: Date.now() + 35_000 };
    const result = await client(origin, cleanupKey)("reconcile", request, AbortSignal.timeout(35_000));
    if (result.status !== "reconciled") throw Error();
    return;
  }
  if (process.argv.length !== 2) throw Error();
  const key = secret(env.ANALYSIS_SIGNING_KEY);
  const config = z
    .object({
      AZURE_CLIENT_ID: z.guid(),
      ANALYSIS_ENABLED: z.enum(["true", "false"]),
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
  const ledger = new Ledger(db, Number(config.ANALYSIS_MONTHLY_LIMIT));
  const sandbox = azure({
    endpoint: config.SANDBOX_ENDPOINT,
    group: config.SANDBOX_GROUP,
    diskImage: config.SANDBOX_DISK_IMAGE,
    runnerImage: config.SANDBOX_RUNNER_IMAGE,
    clientId: config.AZURE_CLIENT_ID,
  });
  const handler = controller(
    { origin, key, cleanupKey, enabled: config.ANALYSIS_ENABLED === "true" },
    ledger,
    sandbox,
  );
  server(handler).listen(8080, "0.0.0.0");
}
start().catch(() => {
  console.error("Analysis controller unavailable");
  process.exitCode = 1;
});
