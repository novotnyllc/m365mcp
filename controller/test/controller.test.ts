import { afterEach, expect, test, vi } from "vitest";
import { lostCreate } from "../../scripts/test/sandbox-scenarios.ts";
import { client, mac } from "../../sidecar/src/analysis-wire.ts";
import { ConfigurationError } from "../src/sandbox.ts";
import { config, fixture, frame, plan, reservation } from "./fixture.ts";

afterEach(() => vi.useRealTimers());

test("authenticate purpose, caller, audience, payload and expiry before accounting", async () => {
  const f = fixture();
  const b = reservation();
  for (const [key, purpose, origin, body] of [
    [config.cleanupKey, "reserve", config.origin, b],
    [config.key, "launch", config.origin, b],
    [config.key, "reserve", config.origin + "2", b],
    [config.key, "reserve", config.origin, reservation(2)],
  ] as const) {
    const signature = mac(key, purpose, origin, JSON.stringify(body));
    await expect(f.handler("reserve", signature, JSON.stringify(b), f.signals)).rejects.toThrow();
  }
  const badJob = { nonce: "a".repeat(32), deadline: Date.now() + 35000 };
  await expect(f.post("reconcile", badJob, f.signals)).rejects.toThrow();
  await expect(f.reserve({ ...b, deadline: Date.now() - 1 })).rejects.toThrow();
  expect(await f.reserve({ ...b, deadline: Date.now() + 120000 })).toEqual({ status: "unavailable" });
  expect(f.db.rows.size).toBe(0);
  expect(f.sandbox.inventory).not.toHaveBeenCalled();
});

test("reject mismatches, unsupported options, extra aliases and changed code, then consume one claim across replicas", async () => {
  const f = fixture();
  const b = reservation();
  const other = fixture(1000, f.db);
  expect(await f.reserve(b)).toEqual({ status: "reserved" });
  const data = { ...b, plan, inputs: { input1: [] } };
  for (const changed of [
    { run: reservation(2).run },
    { grant: reservation(1, 2).grant },
    { tenant: reservation(1, 1, 2).tenant },
    { deadline: b.deadline - 1 },
    { seconds: 121 },
    { group: "other" },
    { plan: { ...plan, program: "altered" } },
    { inputs: { input1: [{ day: "2026-01-01", isRead: true, id: "private" }] } },
    { inputs: { input1: [], input2: [] } },
    { inputs: { input1: [{ day: "2025-12-31", isRead: false }] } },
    { inputs: { input1: [{ day: "2026-01-01", isCancelled: true }] } },
  ]) {
    const body = { ...data, ...changed };
    expect(await f.post("launch", body, f.signals)).toEqual({ status: "unavailable" });
  }
  expect(f.sandbox.create).not.toHaveBeenCalled();
  const replies = await Promise.all([f.launch(b), other.launch(b)]);
  expect(replies.map((r) => r.status).sort()).toEqual(["complete", "unavailable"]);
  expect(f.sandbox.create.mock.calls.length + other.sandbox.create.mock.calls.length).toBe(1);
  expect(await other.reserve(b)).toEqual({ status: "closed" });
  expect(await other.launch(b)).toEqual({ status: "unavailable" });
  expect(await other.reserve({ ...b, digest: "0".repeat(64) })).toEqual({ status: "conflict" });
});

test("competing reservations and cancellation cannot bypass monthly cap, expired counters remain bounded", async () => {
  const f = fixture(1);
  const other = fixture(1, f.db);
  const a = reservation(),
    b = reservation(2, 2);
  const results = await Promise.all([f.reserve(a), other.reserve(b)]);
  expect(results.map((r) => r.status).sort()).toEqual(["quota", "reserved"]);
  const winner = results[0]?.status === "reserved" ? a : b;
  await f.post("cancel", winner, f.signals);
  expect(await other.reserve(reservation(3, 3))).toEqual({ status: "quota" });
  expect(f.db.rows.size).toBe(8);
  for (const { id, value } of f.db.rows.values()) {
    if (id === "admission") {
      expect(value).toMatchObject({ active: [] });
      expect(value).not.toHaveProperty("ttl");
      continue;
    }
    expect(value).toMatchObject({ ttl: 35 * 86400 });
    if (!id.startsWith("run-")) expect(value).toMatchObject({ attempts: 1, seconds: 1 });
  }
});

test("per-grant, tenant and deployment concurrency cannot be reset by a new key", async () => {
  const f = fixture();
  const requests = [
    reservation(),
    reservation(2),
    reservation(3, 2),
    reservation(4, 3),
    reservation(5, 4, 2),
    reservation(6, 5, 2),
    reservation(7, 6, 3),
  ];
  const outcomes = [];
  for (const r of requests) outcomes.push((await f.reserve(r)).status);
  expect(outcomes).toEqual(["reserved", "quota", "reserved", "quota", "reserved", "reserved", "quota"]);
  expect(await f.reserve(requests[0]!)).toEqual({ status: "pending" });
  expect(f.db.rows.get("admission")!.value).toMatchObject({ active: expect.any(Array) });
});

test("a concurrent operator pause defeats the launch CAS and survives cleanup and a new revision", async () => {
  const f = fixture();
  const b = reservation();
  await f.reserve(b);
  f.db.beforeCommit = () => {
    f.db.pause();
    f.db.beforeCommit = () => {};
  };
  expect(await f.launch(b)).toEqual({ status: "unavailable" });
  await f.post("cancel", b, f.signals);
  await f.cleanup();
  expect(await fixture(1000, f.db).reserve(reservation(2))).toEqual({ status: "unavailable" });
  expect(f.sandbox.create).not.toHaveBeenCalled();
});

test("at the deadline a lost create keeps all headroom until a late guest is found and deletion is proven", async () => {
  vi.useFakeTimers({ toFake: ["Date"] });
  const start = Date.parse("2026-01-01T00:00:00Z");
  vi.setSystemTime(start);
  const f = fixture(1);
  const b = reservation();
  f.sandbox.create.mockRejectedValueOnce(Error("private error"));
  for (const { atMs, event } of lostCreate) {
    vi.setSystemTime(start + atMs);
    switch (event) {
      case "reserve-last-slot":
        expect(await f.reserve(b)).toEqual({ status: "reserved" });
        break;
      case "create-no-ack":
        expect(await f.launch(b)).toEqual({ status: "unavailable" });
        break;
      case "deadline":
        await expect(f.launch(b)).rejects.toThrow();
        break;
      case "empty-inventory":
        expect(await f.cleanup()).toEqual({ status: "unavailable" });
        break;
      case "reject-competing-request":
        expect(await f.reserve(reservation(2, 2))).toEqual({ status: "unavailable" });
        break;
      case "late-arrival":
        f.sandbox.inventory.mockResolvedValue([{ id: "late", run: b.run }]);
        break;
      case "reconcile-delete":
        f.sandbox.remove.mockImplementation(async () => {
          f.sandbox.inventory.mockResolvedValue([]);
        });
        expect(await f.cleanup()).toEqual({ status: "reconciled" });
        break;
      case "confirm-absent": {
        expect(await f.cleanup()).toEqual({ status: "reconciled" });
        expect(f.db.rows.get("admission")?.value).toMatchObject({ active: [], incident: false });
      }
    }
  }
  expect(f.sandbox.create).toHaveBeenCalledTimes(1);
  expect(f.sandbox.run).not.toHaveBeenCalled();
  expect(f.sandbox.remove).toHaveBeenCalledWith("late", expect.any(AbortSignal), expect.any(Object));
  expect(f.db.rows.get("deployment-2026-01")?.value).toMatchObject({ attempts: 1, seconds: 122 });
  expect(await f.reserve(reservation(3, 3))).toEqual({ status: "quota" });
  expect(f.logs.join()).not.toContain("private error");
});

test("failed deletion withholds a valid result and keeps launch admission closed", async () => {
  const f = fixture();
  const b = reservation();
  await f.reserve(b);
  f.sandbox.remove.mockRejectedValueOnce(Error("canary"));
  expect(await f.launch(b)).toEqual({ status: "unavailable" });
  expect(await f.reserve(reservation(2, 2))).toEqual({ status: "unavailable" });
  f.sandbox.inventory.mockResolvedValue([{ id: "guest", run: b.run }]);
  expect(await f.cleanup()).toEqual({ status: "reconciled" });
  expect(await f.reserve(reservation(2, 2))).toEqual({ status: "reserved" });
  expect(f.logs.join()).not.toContain("canary");
});

test("disconnected exec uses an independent delete deadline, no output or replay", async () => {
  const f = fixture();
  const b = reservation();
  await f.reserve(b);
  const abort = new AbortController();
  f.sandbox.run.mockImplementationOnce(async () => {
    abort.abort();
    throw Error("canary");
  });
  await expect(f.launch(b, abort.signal)).rejects.toThrow();
  expect(f.sandbox.remove.mock.calls[0]?.[1].aborted).toBe(false);
  expect(await f.launch(b)).toEqual({ status: "unavailable" });
  expect(f.sandbox.run).toHaveBeenCalledTimes(1);
});

test("reject invalid frames, duplicate keys, wrong dates, noninteger and out-of-bound rows and still clean up", async () => {
  const f = fixture();
  const row = { day: "2026-01-01", unread: 0, meetings: 1 };
  const malformed = [
    Buffer.from([0]),
    Buffer.concat([frame(), frame()]),
    frame(" ".repeat(8193)),
    frame('{"rows":[],"rows":[]}'),
    frame('{"rows":[{"day":"2026-01-01","meetings":0,"unread":1e1000}]}'),
    ...[
      [row, row],
      [{ ...row, id: "canary" }],
      [{ ...row, day: "2026-02-30" }],
      [{ ...row, day: "2026-01-08" }],
      [{ ...row, meetings: -1 }],
      [{ ...row, meetings: 1.1 }],
      [{ ...row, unread: 401 }],
    ].map((rows) => frame(JSON.stringify({ rows }))),
  ];
  for (const [index, data] of malformed.entries()) {
    f.sandbox.run.mockResolvedValueOnce(data);
    const b = reservation(index + 1);
    await f.reserve(b);
    expect(await f.launch(b)).toEqual({ status: "unavailable" });
  }
  expect(f.sandbox.remove).toHaveBeenCalledTimes(malformed.length);
  expect(f.logs.join()).not.toContain("canary");
});

test("explicit provider policy failures disclose no details, run cleanup only for created guests", async () => {
  const f = fixture();
  const first = reservation(),
    second = reservation(2);
  f.sandbox.create.mockRejectedValueOnce(new ConfigurationError("canary"));
  await f.reserve(first);
  expect(await f.launch(first)).toEqual({ status: "configuration" });
  f.sandbox.run.mockRejectedValueOnce(new ConfigurationError("canary"));
  await f.reserve(second);
  expect(await f.launch(second)).toEqual({ status: "configuration" });
  expect(f.sandbox.remove).toHaveBeenCalledTimes(1);
  expect(f.logs.join()).not.toContain("canary");
});

test("reconciliation accepts only a signed job, never caller-controlled IDs, and rejects ambiguous resources", async () => {
  const f = fixture();
  const job = client(config.origin, config.cleanupKey, f.send);
  const body = { deadline: Date.now() + 35000, nonce: "f".repeat(32), guest: "other" };
  expect(await job("reconcile", body, f.signals)).toEqual({ status: "unavailable" });
  expect(f.sandbox.inventory).not.toHaveBeenCalled();
  f.sandbox.inventory.mockResolvedValue([{ id: "unrelated", run: "" }]);
  const signedJob = { deadline: Date.now() + 35000, nonce: "f".repeat(32) };
  expect(await job("reconcile", signedJob, f.signals)).toEqual({ status: "unavailable" });
  expect(await job("reconcile", signedJob, f.signals)).toEqual({ status: "unavailable" });
  expect(f.sandbox.inventory).toHaveBeenCalledTimes(1);
  expect(f.sandbox.remove).not.toHaveBeenCalled();
  expect(await f.reserve(reservation())).toEqual({ status: "unavailable" });
});

test("after a controller crash the overdue lease blocks new work until an independent sweep hours later", async () => {
  vi.useFakeTimers({ toFake: ["Date"] });
  const start = Date.parse("2026-01-01T00:00:00Z");
  vi.setSystemTime(start);
  const f = fixture();
  const b = reservation();
  await f.reserve(b);
  expect(await f.ledger.launch(b, f.signals)).toBe(true);
  vi.setSystemTime(start + 120_001);
  expect(await f.reserve(reservation(2, 2))).toEqual({ status: "unavailable" });
  vi.setSystemTime(start + 3_600_000);
  expect(await f.cleanup()).toEqual({ status: "unavailable" });
  expect(await f.reserve(reservation(2, 2))).toEqual({ status: "unavailable" });
  vi.setSystemTime(start + 4_500_000);
  f.sandbox.inventory.mockResolvedValue([{ id: "recovered", run: b.run }]);
  expect(await f.cleanup()).toEqual({ status: "reconciled" });
  expect(f.sandbox.remove).toHaveBeenCalledWith("recovered", expect.any(AbortSignal), expect.any(Object));
  expect(f.db.rows.get("deployment-2026-01")?.value).toMatchObject({ attempts: 1, seconds: 4500 });
  expect(await f.reserve(reservation(2))).toEqual({ status: "quota" });
  expect(await f.reserve(reservation(2, 2))).toEqual({ status: "reserved" });
});

test("one job cannot clear a pause or race a launch while inventory is unresolved", async () => {
  const f = fixture();
  const entered = Promise.withResolvers<void>();
  const list = Promise.withResolvers<{ id: string; run: string }[]>();
  f.sandbox.inventory.mockImplementationOnce(async () => {
    entered.resolve();
    return list.promise;
  });
  const sweep = f.cleanup();
  await entered.promise;
  expect(await f.reserve(reservation())).toEqual({ status: "unavailable" });
  f.db.pause();
  list.resolve([]);
  await sweep;
  expect(await f.reserve(reservation())).toEqual({ status: "unavailable" });
});

test("reject duplicate run labels, malformed job configuration and shared authority", async () => {
  expect(() => fixture(1001)).toThrow();
  expect(() => fixture(0)).toThrow();
  expect(() => fixture(1000, undefined, { ...config, cleanupKey: config.key })).toThrow();
  const f = fixture();
  const b = reservation();
  await f.reserve(b);
  f.sandbox.create.mockRejectedValueOnce(Error());
  await f.launch(b);
  f.sandbox.inventory.mockResolvedValue([
    { id: "extra", run: b.run },
    { id: "guest", run: b.run },
  ]);
  expect(await f.cleanup()).toEqual({ status: "unavailable" });
  expect(f.sandbox.remove).not.toHaveBeenCalled();
  expect(await f.reserve(reservation(2, 2))).toEqual({ status: "unavailable" });
});

test("reconcile lost verification with durable deletion evidence, retaining the charge", async () => {
  const f = fixture();
  const b = reservation();
  await f.reserve(b);
  f.sandbox.remove.mockImplementationOnce(async (_id, _signal, evidence) => {
    expect(evidence?.acknowledged).toBe(false);
    await evidence!.record();
    throw Error("GET timed out");
  });
  expect(await f.launch(b)).toEqual({ status: "unavailable" });
  expect(await f.reserve(reservation(2, 2))).toEqual({ status: "unavailable" });
  expect(await f.cleanup()).toEqual({ status: "reconciled" });
  expect(f.sandbox.remove.mock.calls[1]?.[2]?.acknowledged).toBe(true);
  expect(await f.reserve(reservation(2, 2))).toEqual({ status: "reserved" });
});

test.each(["", reservation(2).run])(
  "never reconcile a stored ID against a missing or conflicting run label '%s'",
  async (run) => {
    const f = fixture();
    const b = reservation();
    await f.reserve(b);
    f.sandbox.remove.mockRejectedValueOnce(Error());
    await f.launch(b);
    f.sandbox.remove.mockClear();
    f.sandbox.inventory.mockResolvedValue([{ id: "guest", run }]);
    expect(await f.cleanup()).toEqual({ status: "unavailable" });
    expect(f.sandbox.remove).not.toHaveBeenCalled();
    expect(f.db.rows.get("admission")?.value).toMatchObject({
      incident: true,
      active: [{ stage: "uncertain", run: b.run, guest: "guest" }],
    });
  },
);
