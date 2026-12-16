import type { Container } from "@azure/cosmos";
import { afterEach, expect, test, vi } from "vitest";
import { adapter } from "../src/store.ts";
import { fixture, reservation } from "./fixture.ts";

const signal = new AbortController().signal;
const changes = [
  { id: "admission", etag: "v1", value: { paused: false } },
  { id: "run-123", value: { digest: "hash" } },
];

afterEach(() => vi.useRealTimers());

test("Cosmos uses one partition, conditional replace + create and verifies every child response", async () => {
  const batch = vi
    .fn()
    .mockResolvedValueOnce({ code: 200, result: [{ statusCode: 200 }, { statusCode: 201 }] });
  const store = adapter({ items: { batch } } as unknown as Container);
  expect(await store.commit(changes, signal)).toBe(true);
  expect(batch).toHaveBeenCalledWith(
    [
      {
        operationType: "Replace",
        id: "admission",
        resourceBody: { pk: "analysis", id: "admission", paused: false },
        ifMatch: "v1",
      },
      { operationType: "Create", resourceBody: { pk: "analysis", id: "run-123", digest: "hash" } },
    ],
    "analysis",
    { abortSignal: signal },
  );
  for (const code of [409, 412]) {
    batch.mockRejectedValueOnce(new Error("batch", { cause: { code } }));
    expect(await store.commit(changes, signal)).toBe(false);
    batch.mockResolvedValueOnce({ code: 424, result: [{ statusCode: 424 }, { statusCode: code }] });
    expect(await store.commit(changes, signal)).toBe(false);
  }
  for (const response of [
    { code: 404 },
    { code: 429 },
    { code: 200 },
    { code: 200, result: [{ statusCode: 200 }] },
    { code: 200, result: [{ statusCode: 200 }, { statusCode: 503 }] },
    { code: 200, result: [{ statusCode: 200 }, {}] },
  ]) {
    batch.mockResolvedValueOnce(response);
    await expect(store.commit(changes, signal)).rejects.toThrow();
  }
  batch.mockRejectedValueOnce(new Error("lost ack"));
  await expect(store.commit(changes, signal)).rejects.toThrow();
});

test("Cosmos refuses missing ETags, wrong items or incomplete point reads", async () => {
  const read = vi.fn();
  const item = vi.fn().mockReturnValue({ read });
  const store = adapter({ item } as unknown as Container);
  const resource = { pk: "analysis", id: "admission", _etag: "value" };
  read.mockResolvedValueOnce({ statusCode: 200, resource });
  expect(await store.read("admission", signal)).toEqual({ id: "admission", etag: "value", value: resource });
  expect(item).toHaveBeenCalledWith("admission", "analysis");
  read.mockResolvedValueOnce({ statusCode: 404 });
  expect(await store.read("admission", signal)).toBeUndefined();
  for (const invalid of [
    { statusCode: 200 },
    { statusCode: 429 },
    { statusCode: 200, resource: { ...resource, _etag: undefined } },
    { statusCode: 200, resource: { ...resource, pk: "other" } },
    { statusCode: 200, resource: { ...resource, id: "other" } },
  ]) {
    read.mockResolvedValueOnce(invalid);
    await expect(store.read("admission", signal)).rejects.toThrow();
  }
});

test("a lost launch claim acknowledgement never creates or replays a guest", async () => {
  const f = fixture(),
    b = reservation();
  await f.reserve(b);
  const original = f.db.commit.bind(f.db);
  vi.spyOn(f.db, "commit").mockImplementationOnce(async (changes) => {
    await original(changes);
    throw Error();
  });
  expect(await f.launch(b)).toEqual({ status: "unavailable" });
  expect(await f.launch(b)).toEqual({ status: "unavailable" });
  expect(f.sandbox.create).not.toHaveBeenCalled();
});

test("unavailable or malformed counters reject admission, and stale writes cannot bypass exhausted capacity", async () => {
  const f = fixture(1);
  const day = new Date().toISOString().slice(0, 10);
  f.db.rows.set("deployment-" + day, { id: "deployment-" + day, etag: "x", value: { attempts: -1 } });
  expect(await f.reserve(reservation())).toEqual({ status: "unavailable" });
  f.db.rows.clear();
  f.db.beforeCommit = () => {
    f.db.rows.set("deployment-" + day.slice(0, 7), {
      id: "deployment-" + day.slice(0, 7),
      etag: "x",
      value: { attempts: 1, seconds: 1 },
    });
    f.db.beforeCommit = () => {};
  };
  expect(await f.reserve(reservation())).toEqual({ status: "quota" });
  expect(f.sandbox.create).not.toHaveBeenCalled();
});

test("admission closes expired reservations across UTC day/month boundaries and retains their claims", async () => {
  vi.useFakeTimers({ toFake: ["Date"] });
  vi.setSystemTime(Date.parse("2026-01-31T23:59:50Z"));
  const f = fixture(1),
    b = reservation();
  await f.reserve(b);
  vi.setSystemTime(Date.parse("2026-02-01T00:00:10Z"));
  expect(await f.reserve(reservation(2, 2, 2))).toEqual({ status: "reserved" });
  expect(f.db.rows.get("deployment-2026-01")?.value).toMatchObject({ attempts: 1, seconds: 15 });
  expect(await f.reserve(reservation())).toEqual({ status: "closed" });
  expect(f.sandbox.inventory).not.toHaveBeenCalled();
  expect(f.db.rows.get("deployment-2026-02")?.value).toMatchObject({ attempts: 1, seconds: 120 });
  expect(f.sandbox.remove).not.toHaveBeenCalled();
});

test("per-grant and per-tenant daily caps survive verified pre-create cancellations", async () => {
  const f = fixture();
  for (let i = 0; i < 50; i++) {
    const b = reservation(i + 1, 1 + Math.floor(i / 20));
    expect(await f.reserve(b)).toEqual({ status: "reserved" });
    await f.post("cancel", b, signal);
    if (i === 19) expect(await f.reserve(reservation(100))).toEqual({ status: "quota" });
  }
  expect(await f.reserve(reservation(101, 4))).toEqual({ status: "quota" });
  expect(await f.reserve(reservation(102, 5, 2))).toEqual({ status: "reserved" });
});

test("deployment cap reserves monthly cleanup independently of the configured ceiling", async () => {
  const f = fixture(1000);
  const id = "deployment-" + new Date().toISOString().slice(0, 7);
  f.db.rows.set(id, { id, etag: "x", value: { attempts: 244, seconds: 244 * 120 } });
  const b = reservation();
  expect(await f.reserve(b)).toEqual({ status: "reserved" });
  expect(await f.launch(b)).toEqual({ status: "complete", result: { rows: [] } });
  expect(await f.reserve(reservation(2))).toEqual({ status: "quota" });
  expect(await f.cleanup()).toEqual({ status: "reconciled" });
  expect(f.db.rows.get(id)?.value).toMatchObject({ attempts: 245, seconds: 245 * 120 });
});

test("pause fences a reserved launch in another revision and preserves reconciliation", async () => {
  const old = fixture();
  const operator = fixture(1000, old.db);
  const b = reservation();
  expect((await old.reserve(b)).status).toBe("reserved");
  await operator.ledger.pause(signal);
  await expect(operator.ledger.resume(signal, async () => true)).rejects.toThrow();
  expect((await old.launch(b)).status).toBe("unavailable");
  expect(old.sandbox.create).not.toHaveBeenCalled();
  expect((await old.cleanup()).status).toBe("reconciled");
  expect((await old.reserve(reservation(2))).status).toBe("unavailable");
  await operator.ledger.resume(signal, async () => true);
  expect((await old.reserve(reservation(2))).status).toBe("reserved");
});

test("resume needs a safe paused state, fresh empty inventory and unchanged admission ETag", async () => {
  const f = fixture();
  await expect(f.ledger.resume(signal, async () => true)).rejects.toThrow();
  await f.ledger.pause(signal);
  await expect(f.ledger.resume(signal, async () => false)).rejects.toThrow();
  await expect(
    f.ledger.resume(signal, async () => {
      await f.ledger.pause(signal);
      return true;
    }),
  ).rejects.toThrow();
  await f.ledger.sweep(Date.now() + 35000, signal);
  await expect(f.ledger.resume(signal, async () => true)).rejects.toThrow();
  const state = f.db.rows.get("admission")!.value as { sweepUntil: number };
  await f.ledger.finishSweep(state.sweepUntil, true, signal);
  await f.ledger.pause(signal);
  expect(f.db.rows.get("admission")?.value).toMatchObject({ paused: true, incident: true });
  await expect(f.ledger.resume(signal, async () => true)).rejects.toThrow();
});

test("denied reservations and replays never write admission state, bursts are limited before storage", async () => {
  const f = fixture(1);
  const b = reservation();
  await f.reserve(b);
  const commit = vi.spyOn(f.db, "commit");
  expect((await f.reserve(b)).status).toBe("pending");
  expect((await f.reserve(reservation(2))).status).toBe("quota");
  expect((await f.reserve({ ...b, digest: "0".repeat(64) })).status).toBe("conflict");
  expect((await f.reserve(reservation(3, 3))).status).toBe("quota");
  expect(commit).not.toHaveBeenCalled();
  await f.launch(b);
  commit.mockClear();
  expect((await f.reserve(b)).status).toBe("closed");
  expect((await f.launch(b)).status).toBe("unavailable");
  const read = vi.spyOn(f.db, "read");
  for (let i = 0; i < 100; i++) await f.reserve(b);
  expect(read.mock.calls.length).toBeLessThanOrEqual(2 * 54);
  expect(commit).not.toHaveBeenCalled();
  expect((await f.cleanup()).status).toBe("reconciled");
});

test("headroom pays scheduled and miscellaneous costs even while paused", async () => {
  expect(() => fixture(1000, undefined, undefined, 292)).toThrow();
  expect(() => fixture(1000, undefined, undefined, 501)).toThrow();
  const paused = fixture(1000, undefined, undefined, 293);
  await paused.ledger.pause(signal);
  await expect(paused.ledger.resume(signal, async () => true)).rejects.toThrow();
  expect((await paused.cleanup()).status).toBe("reconciled");
  const one = fixture(1000, undefined, undefined, 294);
  const b = reservation();
  await one.reserve(b);
  await one.launch(b);
  expect((await one.reserve(reservation(2))).status).toBe("quota");
});

test("reclaim several unlaunched timeouts and admit another tenant in one conditional batch", async () => {
  vi.useFakeTimers({ toFake: ["Date"] });
  const start = Date.parse("2026-01-01T00:00:00Z");
  vi.setSystemTime(start);
  const f = fixture();
  await f.reserve(reservation(1, 1, 1));
  await f.reserve(reservation(2, 2, 1));
  vi.setSystemTime(start + 15_000);
  const writes = vi.spyOn(f.db, "commit");
  expect((await f.reserve(reservation(3, 3, 2))).status).toBe("reserved");
  expect(writes).toHaveBeenCalledTimes(1);
  const batch = writes.mock.calls[0]![0];
  expect(new Set(batch.map((c) => c.id)).size).toBe(batch.length);
  expect(batch.find((c) => c.id === "admission")?.etag).toBeTruthy();
  expect(f.db.rows.get("deployment-2026-01")?.value).toMatchObject({ attempts: 3, seconds: 150 });
  expect(f.db.rows.get("tenant-" + reservation().tenant + "-2026-01")?.value).toMatchObject({
    attempts: 2,
    seconds: 30,
  });
  expect((await f.reserve(reservation(1))).status).toBe("closed");
  expect((await f.reserve(reservation(2, 2))).status).toBe("closed");
  expect(f.sandbox.create).not.toHaveBeenCalled();
});

test("late stale launch cannot claim a reservation reclaimed by another replica", async () => {
  vi.useFakeTimers({ toFake: ["Date"] });
  const start = Date.parse("2026-01-01T00:00:00Z");
  vi.setSystemTime(start);
  const f = fixture(),
    next = fixture(1000, f.db),
    b = reservation();
  await f.reserve(b);
  const pending = Promise.withResolvers<void>(),
    release = Promise.withResolvers<void>();
  const original = f.db.commit.bind(f.db);
  vi.spyOn(f.db, "commit").mockImplementationOnce(async (changes) => {
    pending.resolve();
    await release.promise;
    return original(changes);
  });
  const old = f.ledger.launch(b, signal);
  await pending.promise;
  vi.setSystemTime(start + 15_001);
  const reply = await next.reserve(reservation(2, 2, 2));
  release.resolve();
  expect(await old).toBe(false);
  expect(reply.status).toBe("reserved");
  expect(await f.ledger.launch(b, signal)).toBe(false);
  expect(f.db.rows.get("deployment-2026-01")?.value).toMatchObject({ attempts: 2, seconds: 135 });
});

test.each(["creating", "running", "uncertain"])(
  "expired %s cannot be reclaimed as an unused reservation",
  async (stage) => {
    vi.useFakeTimers({ toFake: ["Date"] });
    const f = fixture(),
      b = reservation();
    await f.reserve(b);
    await f.ledger.launch(b, signal);
    if (stage === "running") await f.ledger.acknowledged(b, "guest", signal);
    if (stage === "uncertain") await f.ledger.quarantine(b, undefined, signal);
    vi.setSystemTime(b.deadline + 1);
    expect((await f.reserve(reservation(2, 2, 2))).status).toBe("unavailable");
    expect(f.db.rows.get("admission")?.value).toMatchObject({ active: [{ run: b.run, stage }] });
  },
);

test("expiry of another tenant's unlaunched reservation cannot block a still-valid launch", async () => {
  vi.useFakeTimers({ toFake: ["Date"] });
  const f = fixture(),
    first = reservation();
  await f.reserve(first);
  vi.setSystemTime(first.deadline - 5000);
  const second = reservation(2, 2, 2);
  await f.reserve(second);
  vi.setSystemTime(first.deadline);
  expect((await f.launch(second)).status).toBe("complete");
  expect((await f.reserve(reservation())).status).toBe("closed");
});

test("an intervening launch claim defeats a stale expiration and its entire refund", async () => {
  vi.useFakeTimers({ toFake: ["Date"] });
  const f = fixture();
  const b = reservation();
  await f.reserve(b);
  vi.setSystemTime(b.deadline);
  f.db.beforeCommit = () => {
    f.db.beforeCommit = () => {};
    const admission = f.db.rows.get("admission")!;
    const value = admission.value as { active: { stage: string }[] };
    value.active[0]!.stage = "creating";
    admission.etag = String(++f.db.seq);
  };
  expect((await f.reserve(reservation(2, 2, 2))).status).toBe("unavailable");
  expect(f.db.rows.get("admission")?.value).toMatchObject({ active: [{ run: b.run, stage: "creating" }] });
  expect(
    f.db.rows.get("deployment-" + new Date(b.deadline - 15_000).toISOString().slice(0, 7))?.value,
  ).toMatchObject({ attempts: 1, seconds: 120 });
  expect(f.db.rows.has("run-" + reservation(2).run)).toBe(false);
});

test("a delayed sweep charges an unclaimed reservation only up to its signed deadline", async () => {
  vi.useFakeTimers({ toFake: ["Date"] });
  const f = fixture(),
    b = reservation();
  await f.reserve(b);
  vi.setSystemTime(b.deadline + 900_000);
  expect((await f.cleanup()).status).toBe("reconciled");
  expect(
    f.db.rows.get("deployment-" + new Date(b.deadline - 15_000).toISOString().slice(0, 7))?.value,
  ).toMatchObject({ attempts: 1, seconds: 15 });
  expect((await f.reserve(reservation())).status).toBe("closed");
  expect(f.sandbox.remove).not.toHaveBeenCalled();
});
