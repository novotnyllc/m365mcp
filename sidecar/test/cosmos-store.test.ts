import { expect, test, vi } from "vitest";
import { cosmosStore } from "../src/store/cosmos-store.ts";
import { type Change, type Document, Unavailable } from "../src/store/types.ts";
import { env, oid, tid } from "./fixtures.ts";

const sdk = vi.hoisted(() => ({ batch: vi.fn(), read: vi.fn(), query: vi.fn() }));
vi.mock("@azure/cosmos", () => ({
  CosmosClient: class {
    database() {
      return { container: () => ({ items: sdk, item: () => sdk }) };
    }
  },
}));

const db = cosmosStore(env);
const doc: Document = {
  pk: "grant:test", id: "grant", type: "grant", tid, oid, client_id: "client", status: "active",
  created_at: 1, last_used_at: 2, idle_expiry: 100, preset: "test", scopes: ["read"], ttl: 98,
};
const replace: Change = { kind: "replace", id: doc.id, doc, etag: "current" };

test("checks partition and item identities before using read results", async () => {
  sdk.read.mockResolvedValueOnce({}).mockResolvedValueOnce({ resource: doc });
  expect(await db.read(doc.pk, doc.id)).toBeUndefined();
  await expect(db.read("other", doc.id)).rejects.toThrow();
});

test("uses the read ETag and the family partition in one batch", async () => {
  sdk.batch.mockResolvedValueOnce({ code: 200, result: [{ statusCode: 200 }, { statusCode: 204 }] });
  expect(await db.batch(doc.pk, [replace, { kind: "delete", id: "child" }])).toBe(true);
  expect(sdk.batch).toHaveBeenLastCalledWith([
    { operationType: "Replace", resourceBody: doc, id: doc.id, ifMatch: "current" },
    { operationType: "Delete", id: "child" },
  ], doc.pk);
});

test.each([404, 409, 412])("recognizes Cosmos transaction conflict %i", async (code) => {
  sdk.batch.mockResolvedValueOnce({ code: 424, result: [{ statusCode: code }] })
    .mockRejectedValueOnce(new Error("conflict", { cause: { code } }));
  expect(await db.batch(doc.pk, [replace])).toBe(false);
  if (code === 404) await expect(db.batch(doc.pk, [replace])).rejects.toThrow(Unavailable);
  else expect(await db.batch(doc.pk, [replace])).toBe(false);
});

test.each([
  { code: 200, result: [{}] },
  { code: 200, result: [{ statusCode: 100 }] },
  { code: 200, result: [] },
  { code: 429, result: [{ statusCode: 200 }] },
  { code: 200, result: [{ statusCode: 503 }] },
])("requires confirmed success for every operation %#", async (result) => {
  sdk.batch.mockResolvedValueOnce(result);
  await expect(db.batch(doc.pk, [replace])).rejects.toThrow(Unavailable);
});

test("refuses mismatched write identities before issuing a batch", async () => {
  sdk.batch.mockClear();
  await expect(db.batch("other", [replace])).rejects.toThrow();
  await expect(db.batch(doc.pk, [{ ...replace, id: "wrong" }])).rejects.toThrow();
  await expect(db.batch(doc.pk, [{ ...replace, etag: "" }])).rejects.toThrow();
  expect(sdk.batch).not.toHaveBeenCalled();
});

test("distinguishes missing infrastructure from item conflicts and enforces the batch limit", async () => {
  sdk.batch.mockClear().mockResolvedValueOnce({ code: 404, result: [{ statusCode: 404 }] });
  await expect(db.batch(doc.pk, [{ kind: "create", id: doc.id, doc }])).rejects.toThrow(Unavailable);
  await expect(db.batch(doc.pk, Array(101).fill(replace))).rejects.toThrow(Unavailable);
  expect(sdk.batch).toHaveBeenCalledTimes(1);
});
