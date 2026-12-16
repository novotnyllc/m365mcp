// Trusted release workstation only. Verify the tested images before the
// single import. Suppress CLI/SDK diagnostics that may contain credentials.
import { execFileSync } from "node:child_process";
import { setTimeout as wait } from "node:timers/promises";
import { AzureCliCredential } from "@azure/identity";
import {
  endpointForRegion,
  SandboxGroupClient,
  type DiskImagesOperations,
} from "@azure/containerapps-sandbox";
import { z } from "zod";

const digest = z.string().regex(/^[0-9a-f]{64}$/);
const identifier = z.string().regex(/^[\w-][\w.-]{0,127}$/);
const settings = z.object({
  HOME_TID: z.guid(),
  SUBSCRIPTION: z.guid(),
  RG: identifier,
  BASE_NAME: z.string().regex(/^[a-z][a-z0-9-]{2,19}$/),
  REVIEWED_SHA: z.string().regex(/^[0-9a-f]{40}$/),
  SIDECAR_DIGEST_HEX: digest,
  CONTROLLER_DIGEST_HEX: digest,
  RUNNER_DIGEST_HEX: digest,
  SANDBOX_GROUP_ID: z.string(),
  SANDBOX_DISK_IMAGE: identifier.optional(),
});
type Disk = Pick<DiskImagesOperations, "create" | "get">;
type Release = z.infer<typeof settings>;
function command(program: string, args: string[]) {
  return execFileSync(program, args, { encoding: "utf8", stdio: ["ignore", "pipe", "pipe"], timeout: 90000 });
}
function open(c: Release): Disk {
  // Azure CLI rejects --tenant with --subscription. The account check already verified both.
  const credential = new AzureCliCredential({ subscription: c.SUBSCRIPTION });
  const client = new SandboxGroupClient(
    credential,
    endpointForRegion("eastus2"),
    c.SUBSCRIPTION,
    c.RG,
    c.BASE_NAME + "-analysis",
    {
      apiVersion: "2026-09-01-preview",
      retryOptions: { maxRetries: 0 },
      redirectOptions: { maxRetries: 0 },
    },
  );
  for (const name of ["proxyPolicy", "tracingPolicy", "logPolicy"]) client.pipeline.removePolicy({ name });
  let submitted = false;
  client.pipeline.addPolicy(
    {
      name: "oneImport",
      async sendRequest(request, next) {
        if (request.method !== "GET") {
          if (submitted || request.method !== "POST") throw Error();
          submitted = true;
        }
        return next(request);
      },
    },
    { afterPhase: "Sign" },
  );
  return client.diskImages;
}

export async function importRunner(env: NodeJS.ProcessEnv, run = command, disks = open) {
  const c = settings.parse(env);
  const group =
    "/subscriptions/" +
    c.SUBSCRIPTION +
    "/resourceGroups/" +
    c.RG +
    "/providers/Microsoft.App/sandboxGroups/" +
    c.BASE_NAME +
    "-analysis";
  if (group.toLowerCase() !== c.SANDBOX_GROUP_ID.toLowerCase()) throw Error();
  const account = JSON.parse(
    run("az", ["account", "show", "--subscription", c.SUBSCRIPTION, "--output", "json"]),
  );
  if (
    account.id !== c.SUBSCRIPTION ||
    account.tenantId !== c.HOME_TID ||
    account.environmentName !== "AzureCloud"
  )
    throw Error();
  const runner = "ghcr.io/novotnyllc/m365mcp-runner@sha256:" + c.RUNNER_DIGEST_HEX;
  for (const image of [
    "ghcr.io/novotnyllc/entra-mcp-auth-proxy@sha256:" + c.SIDECAR_DIGEST_HEX,
    "ghcr.io/novotnyllc/m365mcp-controller@sha256:" + c.CONTROLLER_DIGEST_HEX,
    runner,
  ])
    run("gh", [
      "attestation",
      "verify",
      "oci://" + image,
      "--repo",
      "novotnyllc/m365mcp",
      "--deny-self-hosted-runners",
      "--signer-workflow",
      "novotnyllc/m365mcp/.github/workflows/publish-sidecar.yml",
      "--source-ref",
      "refs/heads/main",
      "--source-digest",
      c.REVIEWED_SHA,
    ]);
  const disk = disks(c);
  const signal = AbortSignal.timeout(300000);
  const options = { abortSignal: signal };
  const id =
    c.SANDBOX_DISK_IMAGE ??
    identifier.parse((await disk.create({ source: { kind: "registry", imageUrl: runner } }, options)).id);
  for (;;) {
    signal.throwIfAborted();
    const current = await disk.get(id, options);
    if (current.id !== id || current.status.state === "Failed" || current.status.errorMessage) throw Error();
    if (current.status.state === "Ready") {
      const { base, entrypoint, cmd } = current.image;
      if (
        base !== runner ||
        !(
          entrypoint == null ||
          (Array.isArray(entrypoint) && entrypoint.length === 1 && entrypoint[0] === "/runner/idle")
        ) ||
        !(cmd == null || (Array.isArray(cmd) && !cmd.length))
      )
        throw Error();
      return id;
    }
    await wait(2000, undefined, { signal });
  }
}

if (import.meta.main) {
  try {
    console.log(await importRunner(process.env));
  } catch {
    console.error(
      "Release verification or disk import incomplete. Inspect group inventory before retrying. Reuse a verified disk ID for readback.",
    );
    process.exitCode = 1;
  }
}
