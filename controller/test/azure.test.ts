import type { SandboxExecEvent, SandboxExecSession, SandboxGroupClientOptionalParams } from "@azure/containerapps-sandbox";
import { expect, test, vi } from "vitest";
import { transportContract } from "../../scripts/test/sandbox-scenarios.ts";
import { azure } from "../src/azure.ts";
import { ConfigurationError } from "../src/sandbox.ts";
import { controller } from "../src/controller.ts";
import { config as signing, fixture as ledgerFixture, reservation, plan } from "./fixture.ts";
import { mac } from "../../sidecar/src/analysis-wire.ts";

const run = "23".repeat(16);
const id = "guest-1";
const scope = "/subscriptions/00000000-0000-0000-0000-000000000001/resourceGroups/test";
const config = {
  clientId: "00000000-0000-0000-0000-000000000002",
  endpoint: "https://management.eastus2.azuredevcompute.io",
  group: scope + "/providers/Microsoft.App/sandboxGroups/analysis",
  diskImage: "private-disk-id",
  runnerImage: "ghcr.io/novotnyllc/m365mcp-runner@sha256:" + "ab".repeat(32),
};
const base = config.endpoint + scope + "/sandboxGroups/analysis/";
const version = "2026-09-01-preview";
const image = { id: config.diskImage, labels: {}, image: { base: config.runnerImage }, status: { state: "Ready" } };
const create = {
  labels: { run },
  sourcesRef: { diskImage: { id: config.diskImage, isPublic: false } },
  resources: { cpu: "250m", memory: "512Mi", disk: "5120Mi" },
  egressPolicy: {
    defaultAction: transportContract.create.defaultAction,
    trafficInspection: transportContract.create.inspection,
    enforcementMode: "Enforced",
    hostRules: [], rules: [],
  },
  lifecycle: {
    autoSuspendPolicy: { enabled: false, mode: "None" },
    autoDeletePolicy: { enabled: true, trigger: "AfterCreation", deleteIntervalInSeconds: 120 },
  },
};
const guest = { ...create, id, state: "Running" };
function frame(text: string) {
  const bytes = Buffer.alloc(4 + Buffer.byteLength(text));
  bytes.writeUInt32BE(bytes.length - 4);
  bytes.write(text, 4);
  return bytes;
}
const input = frame(JSON.stringify({ program: "private-text", inputs: { input1: [] } }));
const output = frame('{"rows":[]}');
const stdout = (data: Uint8Array): SandboxExecEvent => ({ type: "stdout", data });
const exit = { type: "exitCode", exitCode: 0 } as const;
const notFound = { status: 404, body: { error: { code: "NotFound" } } };
const evidence = { run, acknowledged: false, async record() {} };
const active = () => new AbortController().signal;
type Reply = { status: number; body?: unknown; headers?: Record<string, string> };
type Route = Reply | (() => Reply | Promise<Reply>);

// Real client, serializers, authentication pipeline and page iterators. No sockets or cloud credentials.
function fixture(events: SandboxExecEvent[] = [stdout(output), exit]) {
  const calls: { route: string; body: unknown; url: string }[] = [];
  const routes: Record<string, Route> = {
    "GET diskimages/private-disk-id": { status: 200, body: image },
    "POST sandboxes": { status: 201, body: guest },
    "GET sandboxes/guest-1": { status: 200, body: guest },
    "DELETE sandboxes/guest-1": () => {
      routes["GET sandboxes/guest-1"] = notFound;
      return { status: 204 };
    },
    "GET sandboxes": { status: 200, body: { value: [] } },
    "GET snapshots": { status: 200, body: { value: [] } },
    "GET volumes": { status: 200, body: { value: [] } },
  };
  const httpClient: NonNullable<SandboxGroupClientOptionalParams["httpClient"]> = {
    async sendRequest(request) {
      const url = new URL(request.url);
      const route = request.method + " " + url.href.split("?")[0]!.slice(base.length);
      const body = request.body ? JSON.parse(String(request.body)) : undefined;
      calls.push({ route, body, url: request.url });
      const handler = routes[route];
      if (!handler || !url.href.startsWith(base) || url.searchParams.get("api-version") !== version) {
        throw new Error("unexpected request");
      }
      const reply = typeof handler === "function" ? await handler() : handler;
      const headers = request.headers;
      headers.set("content-type", "application/json");
      for (const [key, value] of Object.entries(reply.headers ?? {})) headers.set(key, value);
      return { request, status: reply.status, headers, bodyAsText: JSON.stringify(reply.body) };
    },
  };
  const session = {
    sessionId: "acknowledged",
    receive: vi.fn(async (): Promise<SandboxExecEvent> => {
      const next = events.shift();
      if (!next) throw new Error("private EOF");
      return next;
    }),
    sendInput: vi.fn(async (_data: Uint8Array) => {}),
    closeInput: vi.fn(async () => {}),
    resize: vi.fn(async () => {}),
    close: vi.fn(async () => {}),
  } satisfies SandboxExecSession;
  const startExecSession = vi.fn<NonNullable<Parameters<typeof azure>[1]>["startExecSession"]>(async () => session);
  const api = azure(config, {
    credential: { async getToken() { return { token: "synthetic", expiresOnTimestamp: Date.now() + 600_000 }; } },
    httpClient, startExecSession,
  });
  const launch = (signal = active(), bytes: Uint8Array = input, deadline = Date.now() + 2_000) =>
    api.run(id, run, bytes, signal, deadline);
  return { api, launch, startExecSession, session, calls, routes };
}

test("pin the group, digest and controller identity before creating an SDK client", () => {
  for (const bad of [
    { endpoint: config.endpoint + ".example" }, { endpoint: config.endpoint + "/other" },
    { group: "analysis" }, { group: config.group + "/sandboxes" }, { clientId: "" },
    { diskImage: "../public" }, { runnerImage: "runner:latest" }, { runnerImage: "ghcr.io/other@sha256:" + "a".repeat(64) },
  ]) expect(() => azure({ ...config, ...bad })).toThrow(ConfigurationError);
});

test("serialize exactly one private XS guest, run only the supervisor and delete directly", async () => {
  const f = fixture();
  expect(await f.api.create(run, active())).toBe(id);
  const deadline = Date.now() + 1_000;
  const result = await f.launch(active(), input, deadline);
  expect(Buffer.from(result)).toEqual(output);
  await f.api.remove(id, active(), evidence);
  expect(f.calls.map(c => c.route)).toEqual([
    "GET diskimages/private-disk-id", "POST sandboxes", "GET sandboxes/guest-1",
    "DELETE sandboxes/guest-1", "GET sandboxes/guest-1", "GET sandboxes", "GET snapshots", "GET volumes",
  ]);
  expect(f.calls[1]?.body).toStrictEqual(create);
  expect(f.calls.every(c => c.url === base + c.route.split(" ")[1] + "?api-version=" + version)).toBe(true);
  expect(f.startExecSession).toHaveBeenCalledExactlyOnceWith(id, {
    command: "/runner/supervisor", user: "65532", ...transportContract.exec, enableStandardInput: true,
  }, { abortSignal: expect.any(AbortSignal), handshakeTimeoutInMs: expect.any(Number) });
  const timeout = f.startExecSession.mock.calls[0]![2]!.handshakeTimeoutInMs!;
  expect(timeout).toBeGreaterThan(0);
  expect(timeout).toBeLessThanOrEqual(1_000);
  expect(JSON.stringify(f.calls)).not.toContain("private-text");
  expect(f.session.sendInput).toHaveBeenCalledExactlyOnceWith(input);
  expect(f.session.closeInput).toHaveBeenCalledOnce();
  expect(f.session.close).toHaveBeenCalledOnce();
  expect(f.session.resize).not.toHaveBeenCalled();
});

test("refuse unknown, unready and unpinned disks without creating a guest", async () => {
  for (const body of [{ ...image, id: "other" }, { ...image, image: { base: "runner:latest" } },
    { ...image, status: { state: "Creating" } }, { ...image, image: { ...image.image, entrypoint: ["/other"] } }, {}]) {
    const f = fixture();
    f.routes["GET diskimages/private-disk-id"] = { status: 200, body };
    await expect(f.api.create(run, active())).rejects.toThrow(ConfigurationError);
    expect(f.calls.map(c => c.route)).toEqual(["GET diskimages/private-disk-id"]);
  }
});

test("a definitive invalid create is a configuration error, and an unacknowledged create stays uncertain", async () => {
  for (const status of [400, 409, 429, 500, 503, 307, 401, 201, 0]) {
    const f = fixture();
    f.routes["POST sandboxes"] = () => {
      if (!status) throw new Error("private-transport");
      return { status, body: { error: { message: "private-create" } }, headers: {
        location: base + "sandboxes",
        "www-authenticate": 'Bearer error="insufficient_claims", claims="e30="',
        "retry-after": "0",
      } };
    };
    const result = f.api.create(run, active());
    await expect(result).rejects.toThrow();
    if (status === 400) await expect(result).rejects.toThrow(ConfigurationError);
    if (![400, 401].includes(status)) await expect(result).rejects.not.toThrow(ConfigurationError);
    await expect(result).rejects.not.toThrow("private");
    expect(f.calls.filter(c => c.route === "POST sandboxes")).toHaveLength(1);
    expect(f.startExecSession).not.toHaveBeenCalled();
  }
});

test("keep a verified ID and label available to clean up after an incomplete create response", async () => {
  const f = fixture();
  f.routes["POST sandboxes"] = { status: 201, body: { id, labels:{run} } };
  expect(await f.api.create(run, active())).toBe(id);
  await f.api.remove(id, active(), evidence);
  expect(f.calls.filter(c => c.route.startsWith("DELETE"))).toHaveLength(1);
});

test("poll only Creating and require the final GET to match the run before sending input", async () => {
  const f = fixture();
  let polls = 0;
  f.routes["GET sandboxes/guest-1"] = () => ({
    status: 200, body: ++polls === 1 ? { ...guest, state: "Creating" } : guest,
  });
  await f.launch();
  expect(polls).toBe(2);
  expect(f.startExecSession).toHaveBeenCalledOnce();
});

const wrongSettings = [
  { state: "Idle" }, { state: "Stopped" }, { sourcesRef: {} }, { sourcesRef: { diskImage: { id: "other" } } },
  { sourcesRef: { diskImage: { id: config.diskImage, isPublic: true } } },
  ...["snapshot", "pod", "artifactVersion"].map(key => ({ sourcesRef: { ...guest.sourcesRef, [key]: { id: "other" } } })),
  { resources: { ...create.resources, cpu: "1000m" } }, { resources: { ...create.resources, memory: "1Gi" } },
  { resources: { ...create.resources, disk: "10240Mi" } }, { resources: { ...create.resources, disk: undefined } },
  { lifecycle: undefined }, { lifecycle: { ...create.lifecycle, autoSuspendPolicy: { enabled: true, mode: "None" } } },
  { lifecycle: { ...create.lifecycle, autoSuspendPolicy: { enabled: false, mode: "Disk" } } },
  ...[{ enabled: false }, { trigger: "AfterSuspend" }, { deleteIntervalInSeconds: 121 }, { deleteIntervalInDays: 1 }]
    .map(patch => ({ lifecycle: { ...create.lifecycle, autoDeletePolicy: { ...create.lifecycle.autoDeletePolicy, ...patch } } })),
  { egressPolicy: undefined },
  ...[{ trafficInspection: "Partial" }, { trafficInspection: undefined }, { defaultAction: "Allow" }, { enforcementMode: "Audit" },
    { enforcementMode: undefined }, { hostRules: [{ pattern: "*" }] }, { rules: [{ name: "exception" }] },
    { validationWarnings: [{ code: "bad" }] }, { http: { defaultAction: "Allow" } }, { tds: {} }, { postgres: {} }, { transportRules: {} }]
    .map(patch => ({ egressPolicy: { ...create.egressPolicy, ...patch } })),
  { entrypoint: ["/other"] }, { cmd: ["extra"] }, { agentIdentity: {} }, { snapshotId: "snapshot" },
  { appUrl: "https://example.invalid" }, { vnetConnectionName: "private" }, { environment: { KEY: "identity" } },
  { identity: {} }, { telemetryConfig: {} },
  ...["ports", "connections", "gatewayConnections", "credentialRefs", "identitySettings", "volumes", "contentPackageDownloads"]
    .map(key => ({ [key]: ["unapproved"] })),
];
test.each(wrongSettings.map((patch, i) => [i, patch] as const))("unsafe readback #%i prevents exec and still allows deletion", async (_, patch) => {
  const f = fixture();
  f.routes["GET sandboxes/guest-1"] = { status: 200, body: { ...guest, ...patch } };
  const known = await f.api.create(run, active());
  try {
    await expect(f.launch()).rejects.toThrow(ConfigurationError);
  } finally {
    await f.api.remove(known, active(), evidence);
  }
  expect(f.startExecSession).not.toHaveBeenCalled();
  expect(f.session.sendInput).not.toHaveBeenCalled();
});

test("one reader handles split UTF-8 and length bytes concurrently with serialized input and EOF", async () => {
  const split = frame('{"rows":["💧"]}');
  const f = fixture([...Array.from(split, byte => stdout(Uint8Array.of(byte))), exit]);
  const first = Promise.withResolvers<void>();
  const started = Promise.withResolvers<void>();
  f.session.sendInput.mockImplementationOnce(async () => {
    started.resolve();
    await first.promise;
  });
  const data = frame("x".repeat(384 * 1024));
  const result = f.launch(active(), data);
  await started.promise;
  expect(f.session.receive).toHaveBeenCalled();
  expect(f.session.sendInput).toHaveBeenCalledOnce();
  expect(f.session.closeInput).not.toHaveBeenCalled();
  first.resolve();
  expect(Buffer.from(await result)).toEqual(split);
  const sent = f.session.sendInput.mock.calls.map(([part]) => part);
  expect(Math.max(...sent.map(part => part.length))).toBeLessThanOrEqual(8192);
  expect(Buffer.concat(sent)).toEqual(data);
  expect(f.session.closeInput).toHaveBeenCalledOnce();
  expect(f.session.close).toHaveBeenCalledOnce();
});

test("bad frames or elapsed budgets never open a session", async () => {
  const f = fixture();
  for (const data of [input.subarray(0, 3), input.subarray(1), frame(""), frame("x".repeat(384 * 1024 + 1))]) {
    await expect(f.launch(active(), data)).rejects.toThrow();
  }
  await expect(f.launch(active(), input, Date.now())).rejects.toThrow();
  expect(f.startExecSession).not.toHaveBeenCalled();
});

test("lost startup, stream failure and premature closure never replay execution or release partial output", async () => {
  const failures: SandboxExecEvent[][] = [
    [stdout(output)], [exit], [stdout(output), { type: "exitCode", exitCode: 1 }],
    [stdout(output), { type: "closed", code: 1000, reason: "private-ended" }],
    [stdout(output), { type: "error", message: "private-provider" }],
    [stdout(output), { type: "stderr", data: Buffer.from("private-error") }, exit],
    [{ type: "stderr", data: Buffer.alloc(100_000) }, stdout(output), exit],
    [stdout(frame("")), exit], [stdout(input.subarray(0, 3)), exit],
    [stdout(output.subarray(0, -1)), exit], [stdout(output), stdout(output), exit],
    [stdout(Buffer.concat([output, output])), exit], [stdout(frame("x".repeat(8193))), exit],
    [stdout(Buffer.from([255, 255, 255, 255])), exit],
  ];
  for (const events of failures) {
    const f = fixture(events);
    await expect(f.launch()).rejects.toThrow(/^sandbox execution failed$/);
    expect(f.startExecSession).toHaveBeenCalledOnce();
    expect(f.session.close).toHaveBeenCalledOnce();
  }
  const f = fixture();
  f.startExecSession.mockRejectedValueOnce(new Error("private-ack"));
  await expect(f.launch()).rejects.toThrow(/^sandbox execution failed$/);
  expect(f.startExecSession).toHaveBeenCalledOnce();
  expect(f.session.sendInput).not.toHaveBeenCalled();
  for (const method of ["sendInput", "closeInput", "close"] as const) {
    const bad = fixture();
    bad.session[method].mockRejectedValueOnce(new Error("private"));
    await expect(bad.launch()).rejects.toThrow(/^sandbox execution failed$/);
    expect(bad.session.close).toHaveBeenCalledOnce();
  }
});

test("cancellation while provisioning never sends input and leaves cleanup independent", async () => {
  const f = fixture();
  const cancel = new AbortController();
  const known = await f.api.create(run, cancel.signal);
  f.routes["GET sandboxes/guest-1"] = () => {
    cancel.abort();
    return { status: 200, body: guest };
  };
  await expect(f.launch(cancel.signal)).rejects.toThrow();
  expect(f.startExecSession).not.toHaveBeenCalled();
  await f.api.remove(known, active(), evidence);
});

test("cancellation during backpressure releases the session and stops later sends even if a write completes late", async () => {
  const f = fixture();
  const cancel = new AbortController();
  const paused = Promise.withResolvers<void>();
  const started = Promise.withResolvers<void>();
  f.session.sendInput.mockImplementationOnce(async () => {
    started.resolve();
    await paused.promise;
  });
  const pending = f.launch(cancel.signal, frame("x".repeat(16 * 1024)));
  await started.promise;
  cancel.abort();
  await expect(pending).rejects.toThrow(/^sandbox execution failed$/);
  paused.resolve();
  await new Promise(resolve => setImmediate(resolve));
  expect(f.session.close).toHaveBeenCalledOnce();
  expect(f.session.sendInput).toHaveBeenCalledOnce();
  expect(f.session.closeInput).not.toHaveBeenCalled();
  await f.api.remove(id, active(), evidence);
});

test("inventory pages are confined to the dedicated group and include unmatched guests", async () => {
  const f = fixture();
  let page = 0;
  const nextLink = base + "sandboxes?skipToken=abc&api-version=" + version;
  f.routes["GET sandboxes"] = () => ({ status: 200, body: ++page === 1
    ? { value: [{ ...guest, sandboxGroupId: config.group.toUpperCase(), region: "EastUS2" }], nextLink }
    : { value: [{ ...guest, id: "guest-2", labels: {} }] },
  });
  expect(await f.api.inventory(active())).toEqual([{ id, run }, { id: "guest-2", run: "" }]);
  expect(new URL(f.calls[1]!.url).searchParams.get("skipToken")).toBe("abc");
  for (const bad of [
    "https://example.invalid/", base + "volumes", base.replace("analysis", "other") + "sandboxes?skipToken=abc",
    base + "sandboxes?skipToken=abc&api-version=old", base + "sandboxes?skipToken=abc&labels=hidden",
  ]) {
    const other = fixture();
    other.routes["GET sandboxes"] = { status: 200, body: { value: [], nextLink: bad } };
    await expect(other.api.inventory(active())).rejects.toThrow();
    expect(other.calls).toHaveLength(1);
  }
});

test("uncertain delete, visible guest or retained volume/snapshot blocks release", async () => {
  for (const [route, reply] of [
    ["DELETE sandboxes/guest-1", notFound],
    ["DELETE sandboxes/guest-1", { status: 500, body: { error: { message: "private" } } }],
    ["DELETE sandboxes/guest-1", { status: 204 }], // GET still finds the guest
    ["GET sandboxes", { status: 200, body: { value: [guest] } }],
    ["GET sandboxes", { status: 200, body: { value: [{ ...guest, id: "duplicate-label" }] } }],
    ["GET sandboxes", { status: 200, body: { value: [{ ...guest, labels: {} }] } }],
    ["GET volumes", { status: 200, body: { value: [{ name: "persistent" }] } }],
    ["GET snapshots", { status: 200, body: { value: [{ id: "memory" }] } }],
    ["GET volumes", { status: 403, body: { error: { message: "private" } } }],
  ] as const) {
    const f = fixture();
    f.routes[route] = reply;
    await expect(f.api.remove(id, active(), evidence)).rejects.toThrow(/^sandbox deletion unconfirmed$/);
    expect(f.calls.filter(c => c.route.startsWith("DELETE"))).toHaveLength(1);
  }
});

test("an expired or cancelled startup cannot send input, even after a late session acknowledgment", async () => {
  const f = fixture();
  const cancel = new AbortController();
  const entered = Promise.withResolvers<void>();
  const pending = Promise.withResolvers<SandboxExecSession>();
  f.startExecSession.mockImplementationOnce(async () => {
    entered.resolve();
    return pending.promise;
  });
  const outcome = f.launch(cancel.signal);
  await entered.promise;
  cancel.abort();
  await expect(outcome).rejects.toThrow(/^sandbox execution failed$/);
  pending.resolve(f.session);
  await new Promise(resolve => setImmediate(resolve));
  expect(f.startExecSession).toHaveBeenCalledOnce();
  expect(f.session.sendInput).not.toHaveBeenCalled();
  expect(f.session.close).toHaveBeenCalledOnce();
});

test("a slow read is interrupted by the absolute request deadline", async () => {
  const f = fixture();
  f.session.receive.mockImplementationOnce(() => new Promise(() => {}));
  await expect(f.launch(active(), input, Date.now() + 300)).rejects.toThrow(/^sandbox execution failed$/);
  expect(f.startExecSession).toHaveBeenCalledOnce();
  expect(f.session.close).toHaveBeenCalledOnce();
});

test("abort before create and lost create response have distinct cleanup outcomes", async () => {
  const f = fixture();
  await expect(f.api.create(run, AbortSignal.abort())).rejects.toThrow(ConfigurationError);
  expect(f.calls).toEqual([]);
  const abort = new AbortController();
  const dispatched = Promise.withResolvers<void>();
  const late = Promise.withResolvers<Reply>();
  f.routes["POST sandboxes"] = () => {
    dispatched.resolve();
    return late.promise;
  };
  const result = f.api.create(run, abort.signal);
  await dispatched.promise;
  abort.abort();
  await expect(result).rejects.toThrow(/^sandbox creation unconfirmed$/);
  late.resolve({ status: 201, body: guest });
  expect(await f.api.inventory(active())).toEqual([]);
  f.routes["GET sandboxes"] = { status: 200, body: { value: [guest] } };
  expect(await f.api.inventory(active())).toEqual([{ id, run }]);
  f.routes["GET sandboxes"] = { status: 200, body: { value: [] } };
  await f.api.remove(id, active(), evidence);
  expect(f.calls.filter(c => c.route === "POST sandboxes")).toHaveLength(1);
  expect(f.startExecSession).not.toHaveBeenCalled();
});

test("a durable DELETE 204 permits retrying only GET 404 and retained-state inventory", async()=>{
  const f=fixture();
  const id=await f.api.create(run, active());
  let acknowledged=false;
  const record=async()=>{acknowledged=true};
  f.routes["GET snapshots"]={status:500};
  await expect(f.api.remove(id,active(),{run,acknowledged,record})).rejects.toThrow();
  expect(acknowledged).toBe(true);
  f.routes["GET snapshots"]={status:200,body:{value:[]}};
  await f.api.remove(id,active(),{run,acknowledged,record});
  expect(f.calls.filter(c=>c.route.startsWith("DELETE"))).toHaveLength(1);
});

// Exercise cleanup through the actual controller: an unsafe configuration on
// a verified guest requires deletion, while ownership uncertainty forbids it.
async function integrated(f: ReturnType<typeof fixture>) {
  const state = ledgerFixture();
  const b = { ...reservation(), run };
  await state.reserve(b);
  const handle = controller(signing, state.ledger, f.api, () => {});
  const body = JSON.stringify({ ...b, plan, inputs: { input1: [] } });
  const reply = await handle("launch", mac(signing.key, "launch", signing.origin, body), body, active());
  return { state, reply: JSON.parse(reply.body), admission: state.db.rows.get("admission")?.value };
}

for (const route of ["POST sandboxes", "GET sandboxes/guest-1"]) {
  test.each([
    { id: undefined },
    { id: "../invalid" },
    { labels: undefined },
    { labels: {} },
    { labels: { run: "0".repeat(32) } },
    { labels: { run: "0".repeat(32) }, sourcesRef: undefined, unreviewed: true },
    { sandboxGroupId: "other" },
    { region: "westus" },
  ])(route + " quarantines missing or contradictory ownership %#", async (patch) => {
    const f = fixture();
    f.routes[route] = { status: route.startsWith("POST") ? 201 : 200, body: { ...guest, ...patch } };
    const { reply, admission } = await integrated(f);
    expect(reply).toEqual({ status: "unavailable" });
    expect(admission).toMatchObject({ active: [{ run, stage: "uncertain" }] });
    expect(f.calls.some((c) => c.route.startsWith("DELETE"))).toBe(false);
    expect(f.startExecSession).not.toHaveBeenCalled();
  });
}

test("readiness returns another valid ID with the same label: do not delete either guest", async () => {
  const f = fixture();
  f.routes["GET sandboxes/guest-1"] = { status: 200, body: { ...guest, id: "other" } };
  const { reply, admission } = await integrated(f);
  expect(reply).toEqual({ status: "unavailable" });
  expect(admission).toMatchObject({ active: [{ run, guest: id, stage: "uncertain" }] });
  expect(f.calls.some((c) => c.route.startsWith("DELETE"))).toBe(false);
  expect(f.startExecSession).not.toHaveBeenCalled();
});

test("verified ownership and rejected policy still require a confirmed delete", async () => {
  const f = fixture();
  f.routes["GET sandboxes/guest-1"] = { status: 200, body: { ...guest, egressPolicy: undefined } };
  const { reply, admission } = await integrated(f);
  expect(reply).toEqual({ status: "configuration" });
  expect(admission).toMatchObject({ active: [] });
  expect(f.calls.filter((c) => c.route === "DELETE sandboxes/guest-1")).toHaveLength(1);
  expect(f.startExecSession).not.toHaveBeenCalled();
});

test("a later poll contradicting an earlier verified owner is quarantined", async () => {
  const f = fixture();
  let count = 0;
  f.routes["GET sandboxes/guest-1"] = () => ({
    status: 200,
    body: ++count === 1 ? { ...guest, state: "Creating" } : { ...guest, labels: { run: "other" } },
  });
  const { reply, admission } = await integrated(f);
  expect(reply).toEqual({ status: "unavailable" });
  expect(admission).toMatchObject({ active: [{ run, guest: id, stage: "uncertain" }] });
  expect(count).toBe(2);
  expect(f.calls.some((c) => c.route.startsWith("DELETE"))).toBe(false);
  expect(f.startExecSession).not.toHaveBeenCalled();
});

test.each([
  { sandboxGroupId: config.group + "-other" },
  { region: "westus" },
  { sandboxGroupId: 123 },
  { region: ["eastus2"] },
])("reconciliation retains a disputed guest when inventory contradicts its location %#", async patch => {
  const f = fixture();
  f.routes["GET sandboxes/guest-1"] = { status: 200, body: { ...guest, region: "westus" } };
  const { state, admission } = await integrated(f);
  const lease = { run, guest: id, stage: "uncertain" };
  expect(admission).toMatchObject({ active: [lease] });
  const nextLink = base + "sandboxes?skipToken=abc&api-version=" + version;
  let page = 0;
  f.routes["GET sandboxes"] = () => ({
    status: 200, body: ++page === 1 ? { value: [], nextLink } : { value: [{ ...guest, ...patch }] },
  });
  const handle = controller(signing, state.ledger, f.api, () => {});
  const body = JSON.stringify({ nonce: "f".repeat(32), deadline: Date.now() + 30000 });
  const reply = await handle("reconcile", mac(signing.cleanupKey, "reconcile", signing.origin, body), body, active());
  expect(JSON.parse(reply.body)).toEqual({ status: "unavailable" });
  expect(f.calls.map(c => c.route)).not.toContain("DELETE sandboxes/guest-1");
  expect(page).toBe(2);
  expect(state.db.rows.get("admission")?.value).toMatchObject({ active: [lease], incident: true, scanning: false });
  expect(await state.reserve(reservation(2, 2, 2))).toEqual({ status: "unavailable" });
});
