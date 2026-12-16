import { expect, test, vi } from "vitest";
import { importRunner } from "../import-runner.ts";

const c = {
  HOME_TID: "11111111-1111-1111-1111-111111111111",
  SUBSCRIPTION: "22222222-2222-2222-2222-222222222222",
  BASE_NAME: "fixture",
  RG: "test",
  REVIEWED_SHA: "d".repeat(40),
  RUNNER_DIGEST_HEX: "a".repeat(64),
  CONTROLLER_DIGEST_HEX: "b".repeat(64),
  SIDECAR_DIGEST_HEX: "c".repeat(64),
  SANDBOX_GROUP_ID:
    "/subscriptions/22222222-2222-2222-2222-222222222222/resourceGroups/test/providers/Microsoft.App/sandboxGroups/fixture-analysis",
};
function fixture() {
  const base = "ghcr.io/novotnyllc/m365mcp-runner@sha256:" + c.RUNNER_DIGEST_HEX;
  const current = {
    id: "disk",
    image: { base, entrypoint: ["/runner/idle"] },
    labels: {},
    status: { state: "Ready", createdAt: "", updatedAt: "" },
  };
  const client = { create: vi.fn(async () => current), get: vi.fn(async () => current) };
  const command = vi.fn((program: string, args: string[]) => {
    if (program === "az")
      return JSON.stringify({ environmentName: "AzureCloud", id: c.SUBSCRIPTION, tenantId: c.HOME_TID });
    expect(program).toBe("gh");
    expect(args).toContain("--deny-self-hosted-runners");
    expect(args).toContain(c.REVIEWED_SHA);
    return "";
  });
  return {
    client,
    command,
    current,
    run: (env: NodeJS.ProcessEnv = c) => importRunner(env, command, () => client),
  };
}
test("attests three exact images before one private disk import and rechecks a supplied ID", async () => {
  const f = fixture();
  expect(await f.run()).toBe("disk");
  expect(f.command).toHaveBeenCalledTimes(4);
  expect(f.command).toHaveBeenCalledBefore(f.client.create);
  expect(f.client.create).toHaveBeenCalledWith(
    { source: { kind: "registry", imageUrl: f.current.image.base } },
    expect.anything(),
  );
  expect(await f.run({ ...c, SANDBOX_DISK_IMAGE: "disk" })).toBe("disk");
  expect(f.client.create).toHaveBeenCalledTimes(1);
  expect(f.client.get).toHaveBeenCalledTimes(2);
});
test("a rejected runner attestation prevents any disk access", async () => {
  const f = fixture();
  const run = f.command.getMockImplementation()!;
  f.command.mockImplementation((program, args) => {
    if (program === "gh" && args.includes("oci://" + f.current.image.base)) throw Error("untrusted runner");
    return run(program, args);
  });
  await expect(f.run()).rejects.toThrow("untrusted runner");
  expect(f.client.create).not.toHaveBeenCalled();
  expect(f.client.get).not.toHaveBeenCalled();
});
test("ambiguous import, wrong destination, wrong source or stale disk fail closed", async () => {
  const f = fixture();
  await expect(f.run({ ...c, RG: "other" })).rejects.toThrow();
  f.command.mockReturnValueOnce("{}");
  await expect(f.run()).rejects.toThrow();
  expect(f.client.create).not.toHaveBeenCalled();
  f.client.create.mockRejectedValueOnce(Error());
  await expect(f.run()).rejects.toThrow();
  expect(f.client.create).toHaveBeenCalledTimes(1);
  await expect(f.run({ ...c, SANDBOX_DISK_IMAGE: "old" })).rejects.toThrow();
  f.current.image.base += ":latest";
  await expect(f.run({ ...c, SANDBOX_DISK_IMAGE: "disk" })).rejects.toThrow();
});
