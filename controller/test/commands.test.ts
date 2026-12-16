import { expect, test, vi } from "vitest";
import { start } from "../src/index.ts";
import { azure } from "../src/azure.ts";
import { cosmos } from "../src/store.ts";
import { config, env, fixture, reservation } from "./fixture.ts";

vi.mock("../src/store.ts", () => ({ cosmos: vi.fn() }));
vi.mock("../src/azure.ts", () => ({ azure: vi.fn() }));

test("only controller credentials can pause or resume admission, with no public API or job authority", async () => {
  const f = fixture();
  vi.mocked(azure).mockReturnValue(f.sandbox);
  vi.mocked(cosmos).mockReturnValue(f.db);
  const cleanup = {
    ANALYSIS_CONTROLLER_URL: env.ANALYSIS_CONTROLLER_URL,
    ANALYSIS_RECONCILE_KEY: config.cleanupKey.toString("base64"),
  };
  const operator = {
    ...env,
    ...cleanup,
    AZURE_CLIENT_ID: "11111111-1111-1111-1111-111111111111",
    COSMOS_ENDPOINT: "https://test.documents.azure.com:443/",
    COSMOS_DATABASE: "analysis",
    ANALYSIS_ENABLED: "true",
    ANALYSIS_MONTHLY_LIMIT: "1000",
    ANALYSIS_HEADROOM_CENTS: "400",
    SANDBOX_ENDPOINT: "https://management.eastus2.azuredevcompute.io",
    SANDBOX_GROUP: "group",
    SANDBOX_DISK_IMAGE: "disk",
    SANDBOX_RUNNER_IMAGE: "ghcr.io/novotnyllc/m365mcp-runner@sha256:" + "a".repeat(64),
  };
  for (const command of ["pause", "resume"]) {
    await expect(start([command], cleanup)).rejects.toThrow();
    await expect(start([command], env)).rejects.toThrow();
    await expect(start([command, "other"], operator)).rejects.toThrow();
  }
  expect(cosmos).not.toHaveBeenCalled();
  const output = vi.spyOn(console, "log").mockImplementation(() => {});
  try {
    await start(["pause"], operator);
    expect(cosmos).toHaveBeenCalledWith(operator.COSMOS_ENDPOINT, "analysis", operator.AZURE_CLIENT_ID);
    expect(azure).not.toHaveBeenCalled();
    await expect(start(["resume"], { ...operator, ANALYSIS_ENABLED: "false" })).rejects.toThrow();
    f.sandbox.inventory.mockResolvedValueOnce([{ id: "unmatched", run: "" }]);
    await expect(start(["resume"], operator)).rejects.toThrow();
    expect((await f.reserve(reservation())).status).toBe("unavailable");
    await start(["resume"], operator);
    expect((await f.reserve(reservation())).status).toBe("reserved");
    expect(output.mock.calls).toEqual([["Analysis paused"], ["Analysis resumed"]]);
  } finally {
    output.mockRestore();
  }
});

test("cold cleanup waits for readiness before signing once, even while admission is paused", async () => {
  const f = fixture();
  await f.ledger.pause(f.signals);
  const clock = vi.spyOn(Date, "now");
  const transport = vi.spyOn(globalThis, "fetch");
  try {
    const started = Date.now();
    transport.mockResolvedValueOnce(new Response(null, { status: 503 }));
    transport.mockImplementationOnce(async (url, options) => {
      expect(url).toBe(config.origin + "/healthz");
      expect(options?.redirect).toBe("error");
      expect(options?.headers).toBeUndefined();
      clock.mockReturnValue(started + 45_000);
      return new Response(null);
    }).mockImplementationOnce(f.send);
    await start(["cleanup"], { ...env, ANALYSIS_RECONCILE_KEY: config.cleanupKey.toString("base64") });
    expect(f.requests).toHaveLength(1);
    expect(f.requests[0]!.purpose).toBe("reconcile");
    expect(JSON.parse(f.requests[0]!.body).deadline).toBe(started + 45_000 + 35_000);
    expect(f.sandbox.inventory).toHaveBeenCalledOnce();
    expect((await f.reserve(reservation())).status).toBe("unavailable");
  } finally {
    transport.mockRestore();
    clock.mockRestore();
  }
});

test("cleanup fails without replay on denied readiness or a lost signed response", async () => {
  const transport = vi.spyOn(globalThis, "fetch");
  const run = () => start(["cleanup"], { ...env, ANALYSIS_RECONCILE_KEY: config.cleanupKey.toString("base64") });
  try {
    transport.mockResolvedValueOnce(new Response(null, { status: 403 }));
    await expect(run()).rejects.toThrow();
    expect(transport).toHaveBeenCalledOnce();
    transport.mockResolvedValueOnce(new Response(null)).mockRejectedValueOnce(Error("lost response"));
    await expect(run()).rejects.toThrow("lost response");
    expect(transport).toHaveBeenCalledTimes(3);
  } finally {
    transport.mockRestore();
  }
});
