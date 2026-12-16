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

test("expired reservations are swept without a guest and attempts count across UTC day/month boundaries", async () => {
  vi.useFakeTimers({ toFake: ["Date"] });
  vi.setSystemTime(Date.parse("2026-01-31T23:59:50Z"));
  const f = fixture(1),
    b = reservation();
  await f.reserve(b);
  vi.setSystemTime(Date.parse("2026-02-01T00:00:10Z"));
  expect(await f.reserve(reservation(2))).toEqual({ status: "unavailable" });
  expect(await f.cleanup()).toEqual({ status: "reconciled" });
  expect(f.db.rows.get("deployment-2026-01")?.value).toMatchObject({ attempts: 1, seconds: 20 });
  expect(await f.reserve(reservation())).toEqual({ status: "closed" });
  expect(await f.reserve(reservation(2))).toEqual({ status: "reserved" });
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
