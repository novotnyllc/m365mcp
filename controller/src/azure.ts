import { setTimeout as wait } from "node:timers/promises";
import { endpointForRegion, isRestError, SandboxGroupClient, type CreateSandboxRequest,
  type Sandbox as Guest, type SandboxGroupClientOptionalParams, type SandboxesOperations,
} from "@azure/containerapps-sandbox";
import { ManagedIdentityCredential } from "@azure/identity";
import { bounded, execute } from "./azure-stream.ts";
import { ConfigurationError, OwnershipError, type Sandbox } from "./sandbox.ts";

type Config = { endpoint: string; group: string; diskImage: string; runnerImage: string; clientId: string };
type Transport = {
  credential: ConstructorParameters<typeof SandboxGroupClient>[0];
  httpClient: NonNullable<SandboxGroupClientOptionalParams["httpClient"]>;
  startExecSession: SandboxesOperations["startExecSession"];
};

const apiVersion = "2026-09-01-preview";
const guid = /^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/i;
const groupId = /^\/subscriptions\/([^/]+)\/resourceGroups\/([\w.-]+)\/providers\/Microsoft\.App\/sandboxGroups\/([\w.-]+)$/i;
const pinned = /^ghcr\.io\/novotnyllc\/m365mcp-runner@sha256:[0-9a-f]{64}$/;
const runId = /^[0-9a-f]{32}$/;
const validId = (id: unknown): id is string => typeof id === "string" && /^[\w-][\w.-]{0,127}$/.test(id);
const size = { cpu: "250m", memory: "512Mi", disk: "5120Mi" };
const deleteAfterSeconds = 120;

function createRequest(diskImage: string, run: string): CreateSandboxRequest {
  return {
    labels: { run },
    sourcesRef: { diskImage: { id: diskImage, isPublic: false } },
    resources: size,
    egressPolicy: {
      defaultAction: "Deny", trafficInspection: "Full", enforcementMode: "Enforced", hostRules: [], rules: [],
    },
    lifecycle: {
      autoSuspend: { enabled: false, mode: "None" },
      autoDelete: { enabled: true, trigger: "AfterCreation", deleteIntervalSeconds: deleteAfterSeconds },
    },
  };
}

// The generated deserializer discards unknown fields, including create-only options such as
// environment and telemetryConfig. Reject unreviewed settings before accepting a typed readback.
const fields = new Set([
  "id", "labels", "entrypoint", "cmd", "sourcesRef", "resources", "createdAt", "state", "stateDetails",
  "snapshotId", "coldStorageSizeInMB", "ports", "connections", "gatewayConnections", "credentialRefs",
  "egressPolicy", "sandboxGroupId", "region", "lifecycle", "appUrl", "managementUrl", "agentIdentity",
  "volumes", "contentPackageDownloads", "vnetConnectionName", "identitySettings", "outboundIpAddresses",
  "containerStatuses",
]);

function idle(entrypoint: string[] | undefined, cmd: string[] | undefined) {
  return (entrypoint == null || (entrypoint.length === 1 && entrypoint[0] === "/runner/idle")) &&
    (cmd == null || (Array.isArray(cmd) && !cmd.length));
}

function approved(guest: Guest, config: Config) {
  const source = guest.sourcesRef;
  const policy = guest.egressPolicy;
  const suspend = guest.lifecycle?.autoSuspend;
  const deletion = guest.lifecycle?.autoDelete;
  return source.diskImage?.id === config.diskImage && source.diskImage.isPublic === false &&
    source.diskImage.name == null && source.snapshot == null && source.pod == null && source.artifactVersion == null &&
    guest.snapshotId == null && !guest.coldStorageSizeInMb &&
    guest.resources.cpu === size.cpu && guest.resources.memory === size.memory && guest.resources.disk === size.disk &&
    idle(guest.entrypoint, guest.cmd) &&
    guest.agentIdentity == null && guest.customerVnetConnectionName == null && guest.appUrl == null &&
    policy?.defaultAction === "Deny" && policy.trafficInspection === "Full" && policy.enforcementMode === "Enforced" &&
    policy.http == null && policy.tds == null && policy.postgres == null && policy.transportRules == null &&
    [guest.ports, guest.connections, guest.gatewayConnections, guest.credentialRefs,
      guest.identitySettings, guest.volumes, guest.contentPackageDownloads,
      policy.rules, policy.hostRules, policy.validationWarnings].every(v => v == null || (Array.isArray(v) && !v.length)) &&
    suspend?.enabled === false && suspend.mode === "None" &&
    deletion?.enabled === true && deletion.trigger === "AfterCreation" &&
    deletion.deleteIntervalSeconds === deleteAfterSeconds && deletion.deleteIntervalInDays == null;
}

// The scoped endpoint allows omitted location fields, never conflicting
// ones. Validate every inventory page before reducing entries to ID and run.
function checkLocation(guest: Partial<Guest>, config: Config) {
  if ((guest.sandboxGroupId != null && (typeof guest.sandboxGroupId !== "string" ||
        guest.sandboxGroupId.toLowerCase() !== config.group.toLowerCase())) ||
      (guest.region != null && (typeof guest.region !== "string" || guest.region.toLowerCase() !== "eastus2")))
    throw new OwnershipError();
}

// Inspect ownership before deserialization: a malformed policy can throw
// during conversion and must never hide a conflicting run or sandbox ID.
function ownedId(raw: unknown, config: Config, run: string, expected?: string) {
  const guest = raw as Partial<Guest> | undefined;
  if (!validId(guest?.id) || (expected !== undefined && expected !== guest.id) ||
      guest.labels?.run !== run)
    throw new OwnershipError();
  checkLocation(guest, config);
  return guest.id;
}

async function ready(client: SandboxGroupClient, config: Config, id: string, run: string, signal: AbortSignal) {
  if (!validId(id) || !runId.test(run)) throw new OwnershipError();
  for (;;) {
    signal.throwIfAborted();
    const guest = await client.sandboxes.get(id, {
      abortSignal: signal,
      onResponse({ parsedBody }) {
        ownedId(parsedBody, config, run, id);
        if (!parsedBody || Object.keys(parsedBody).some(key => !fields.has(key))) throw new ConfigurationError();
      },
    });
    ownedId(guest, config, run, id);
    if (guest.state === "Running" && approved(guest, config)) return;
    if (guest.state !== "Creating") throw new ConfigurationError();
    await wait(150, undefined, { signal });
  }
}

function checkPage(link: string, collection: string, seen: Set<string>) {
  if (!link.startsWith(collection + "?") && !link.startsWith(new URL(collection).pathname + "?")) throw new Error();
  const url = new URL(link, collection);
  const query = url.searchParams;
  const token = query.get("skipToken");
  if (!token || url.hash ||
      (query.has("api-version") && query.get("api-version") !== apiVersion) ||
      query.size !== (query.has("api-version") ? 2 : 1) || seen.has(token) || seen.size >= 128) throw new Error();
  seen.add(token);
}

async function list(client: SandboxGroupClient, config: Config, collection: string, signal: AbortSignal) {
  const seen = new Set<string>();
  const guests = new Map<string, string>();
  const options = { abortSignal: signal };
  for await (const page of client.sandboxes.list(options).byPage()) {
    if (page.continuationToken != null) checkPage(page.continuationToken, collection, seen);
    for (const guest of page) {
      checkLocation(guest, config);
      if (!validId(guest.id) || guests.has(guest.id) || guests.size >= 1_000) throw new Error();
      const run = guest.labels?.run;
      guests.set(guest.id, typeof run === "string" && runId.test(run) ? run : "");
    }
  }
  for (const pages of [client.snapshots.list(options).byPage(), client.volumes.list(options).byPage()]) {
    const first = await pages.next();
    if (first.done || first.value.length || first.value.continuationToken != null) throw new Error();
  }
  return Array.from(guests, ([id, run]) => ({ id, run }));
}

export function azure(config: Config, transport?: Transport): Sandbox {
  const [, subscription, resourceGroup, group] = groupId.exec(config.group) ?? [];
  const { endpoint, diskImage, runnerImage, clientId } = config;
  if (!subscription || !guid.test(subscription) || !validId(resourceGroup) || !validId(group) ||
      endpoint !== endpointForRegion("eastus2") || !guid.test(clientId) ||
      !validId(diskImage) || !pinned.test(runnerImage)) throw new ConfigurationError();

  const client = new SandboxGroupClient(transport?.credential ?? new ManagedIdentityCredential({ clientId }),
    endpoint, subscription, resourceGroup, group, {
      apiVersion, retryOptions: { maxRetries: 0 }, redirectOptions: { maxRetries: 0 },
      httpClient: transport?.httpClient,
    });
  for (const name of ["proxyPolicy", "tracingPolicy", "logPolicy"]) client.pipeline.removePolicy({ name });
  // The SDK's bearer policy can replay a request on a claims challenge independently of retryOptions.
  const sent = new WeakSet<object>();
  client.pipeline.addPolicy({
    name: "singleAttempt",
    async sendRequest(request, next) {
      if (request.abortSignal?.aborted || sent.has(request)) throw new Error();
      sent.add(request);
      return next(request);
    },
  }, { afterPhase: "Sign" });

  const collection = endpoint + "/subscriptions/" + subscription + "/resourceGroups/" + resourceGroup +
    "/sandboxGroups/" + group + "/sandboxes";
  const start = transport?.startExecSession ?? client.sandboxes.startExecSession;
  async function inventory(signal: AbortSignal) {
    try {
      signal.throwIfAborted();
      return await bounded(signal, list(client, config, collection, signal));
    } catch {
      throw new Error("sandbox inventory unavailable");
    }
  }
  return {
    async create(run, signal) {
      try {
        signal.throwIfAborted();
        if (!runId.test(run)) throw new Error();
        const disk = await bounded(signal, client.diskImages.get(diskImage, { abortSignal: signal }));
        if (disk.id !== diskImage || disk.status.state !== "Ready" || disk.image.base !== runnerImage ||
            !idle(disk.image.entrypoint, disk.image.cmd)) throw new Error();
        signal.throwIfAborted();
      } catch {
        // No POST has been attempted.
        throw new ConfigurationError();
      }

      let acknowledged: string | undefined;
      let rejected = false;
      try {
        const guest = await bounded(signal, client.sandboxes.create(createRequest(diskImage, run), {
          abortSignal: signal,
          onResponse({ status, parsedBody }) {
            rejected = status === 400;
            if (status === 201) acknowledged = ownedId(parsedBody, config, run);
          },
        }));
        if (!acknowledged) throw new OwnershipError();
        return ownedId(guest, config, run, acknowledged);
      } catch (error) {
        if (error instanceof OwnershipError) throw error;
        // Recover only a verified owner if unrelated SDK fields failed to deserialize.
        if (acknowledged) return acknowledged;
        if (rejected && isRestError(error) && error.statusCode === 400) throw new ConfigurationError();
      }
      throw new Error("sandbox creation unconfirmed");
    },

    async run(id, run, input, caller, deadline) {
      const remaining = deadline - Date.now();
      if (!Number.isSafeInteger(remaining) || remaining < 1 || remaining > 15_000) throw new Error("sandbox deadline elapsed");
      const signal = AbortSignal.any([caller, AbortSignal.timeout(remaining)]);
      try {
        await bounded(signal, ready(client, config, id, run, signal));
      } catch (error) {
        if (error instanceof OwnershipError) throw error;
        throw new ConfigurationError();
      }
      try {
        return await bounded(signal, execute(start, id, input, signal, deadline));
      } catch {
        throw new Error("sandbox execution failed");
      }
    },

    async remove(id, signal, evidence) {
      try {
        signal.throwIfAborted();
        if (!validId(id) || !runId.test(evidence.run)) throw new Error();
        if (!evidence.acknowledged) {
          let acknowledged = false;
          await bounded(signal, client.sandboxes.delete(id, {
            abortSignal: signal, onResponse({ status }) { acknowledged = status === 204; },
          }));
          if (!acknowledged) throw new Error();
          await evidence.record();
        }
        let missing = false;
        const absent = await bounded(signal, client.sandboxes.get(id, {
          abortSignal: signal, onResponse({ status }) { missing = status === 404; },
        })).then(() => false, error => missing && isRestError(error) && error.statusCode === 404);
        if (!absent || (await inventory(signal)).some(guest => guest.id === id || guest.run === evidence.run)) throw new Error();
      } catch {
        throw new Error("sandbox deletion unconfirmed");
      }
    },
    inventory,
  };
}
