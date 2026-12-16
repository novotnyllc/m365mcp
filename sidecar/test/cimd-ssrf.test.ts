import { afterEach, expect, test, vi } from "vitest";
import dns from "node:dns/promises";
import https from "node:https";
import { PassThrough, Readable } from "node:stream";
import { EventEmitter } from "node:events";
import { Resolver } from "../src/cimd/resolver.ts";
import { Denied } from "../src/store/types.ts";

const url = "https://client.example.org/doc";
const doc = { client_id: url, redirect_uris: ["https://example.org/ok"] };
afterEach(() => {
  vi.restoreAllMocks();
  vi.useRealTimers();
});

test.each([
  "http://example.org/app",
  "https://other@client.example.org/test",
  "https://client.example.org:444/app",
  "https://127.0.0.1/app",
  "https://[::ffff:127.0.0.1]/app",
  "https://169.254.169.254/login",
  "https://168.63.129.16/app",
  "https://[fe80::1]/app",
  "https://10.0.0.1/app",
  "https://[2001:db8::1]/app",
])("unsafe client URL %s", async (input) => {
  const request = vi.spyOn(https, "get").mockImplementation(() => {
    throw Error();
  });
  await expect(new Resolver([]).resolve(input, "source")).rejects.toThrow(Denied);
  expect(request).not.toHaveBeenCalled();
});
function reply(
  statusCode = 200,
  body: string | Readable = JSON.stringify(doc),
  mime = "application/json",
  headers = {},
  headerDelay = 0,
) {
  return ((options: https.RequestOptions, done: Function) => {
    const request = new EventEmitter();
    queueMicrotask(() => {
      if (statusCode === -1) return request.emit("error", Error("certificate mismatch"));
      if (!statusCode) return;
      if (headerDelay) vi.advanceTimersByTime(headerDelay);
      const stream = typeof body === "string" ? Readable.from([Buffer.from(body)]) : body;
      done(Object.assign(stream, { statusCode, headers: { ...headers, "content-type": mime } }));
    });
    return request;
  }) as unknown as typeof https.get;
}
function mock(...args: Parameters<typeof reply>) {
  vi.spyOn(dns, "lookup").mockResolvedValue([{ address: "8.8.8.8", family: 4 }] as never);
  return vi.spyOn(https, "get").mockImplementation(reply(...args));
}
test("IP pinned, TLS verifies original name, bounded successful cache", async () => {
  const get = mock();
  const resolver = new Resolver(["https://client.example.org/"]);
  expect(await resolver.resolve(url, "src")).toEqual(doc);
  expect(await resolver.resolve(url, "src")).toEqual(doc);
  expect(get.mock.calls[0]?.[0]).toMatchObject({
    hostname: "8.8.8.8",
    servername: "client.example.org",
    rejectUnauthorized: true,
    agent: false,
  });
  expect(dns.lookup).toHaveBeenCalledTimes(1);
});
test.each([
  [301, "{}"],
  [302, "{}"],
  [200, "{}", "text/plain"],
  [200, JSON.stringify({ ...doc, client_id: "wrong" })],
  [200, JSON.stringify(doc) + " ".repeat(16384)],
  [-1, ""],
] as const)("failure %i is negatively cached", async (status, body, mime?: string) => {
  const get = mock(status, body, mime);
  const resolver = new Resolver([]);
  for (let i = 0; i < 2; i++) await expect(resolver.resolve(url, "src")).rejects.toThrow(Denied);
  expect(get).toHaveBeenCalledTimes(1);
});
test("negative cache churn cannot evict an unexpired registration", async () => {
  vi.useFakeTimers();
  const get = mock();
  const resolver = new Resolver([]);
  await resolver.resolve(url, "src");
  get.mockImplementation(reply(404, "{}"));
  for (let i = 0; i < 520; i++) {
    if (i === 260) vi.advanceTimersByTime(60_000);
    await expect(resolver.resolve(url + i, "src" + i)).rejects.toThrow(Denied);
  }
  expect(await resolver.resolve(url, "src")).toEqual(doc);
  expect(get).toHaveBeenCalledTimes(521);
});
test("deadline includes stalled transport", async () => {
  vi.useFakeTimers();
  mock(0);
  const pending = expect(new Resolver([]).resolve(url, "src")).rejects.toThrow(Denied);
  await vi.advanceTimersByTimeAsync(5001);
  await pending;
});
test("mixed public/private answers fail before connecting, limits apply to distinct misses", async () => {
  const get = mock();
  vi.mocked(dns.lookup).mockResolvedValue([
    { address: "8.8.8.8", family: 4 },
    { address: "169.254.169.254", family: 4 },
  ] as never);
  const resolver = new Resolver([]);
  vi.useFakeTimers({ now: Date.UTC(2020, 0, 1) });
  for (let i = 0; i < 32; i++) await expect(resolver.resolve(url + i, "src")).rejects.toThrow(Denied);
  expect(dns.lookup).toHaveBeenCalledTimes(30);
  expect(get).not.toHaveBeenCalled();
});

test.each([
  "no-store", "public, NO-CACHE, max-age=600", "private", "max-age=0", "max-age=60, max-age=0",
  "max-age=invalid", "max-age=300, s-maxage=0",
])("does not reuse a registration with %s", async (control) => {
  const get = mock(200, undefined, undefined, { "cache-control": control });
  const resolver = new Resolver([]);
  await resolver.resolve(url, "src");
  await resolver.resolve(url, "src");
  expect(get).toHaveBeenCalledTimes(2);
});

test("respects short metadata lifetimes and upstream cache age", async () => {
  vi.useFakeTimers({ toFake: ["Date"] });
  const get = mock(200, undefined, undefined, { "cache-control": "public, max-age=10", age: "7" });
  const resolver = new Resolver([]);
  await resolver.resolve(url, "src");
  vi.advanceTimersByTime(2000);
  await resolver.resolve(url, "src");
  expect(get).toHaveBeenCalledTimes(1);
  vi.advanceTimersByTime(1000);
  await resolver.resolve(url, "src");
  expect(get).toHaveBeenCalledTimes(2);
});

const start = Date.UTC(2026, 0, 1);
test("the older of Date and Age controls freshness without counting age twice", async () => {
  vi.useFakeTimers({ now: start, toFake: ["Date"] });
  const get = mock(200, undefined, undefined, {
    "cache-control": "max-age=10", age: "7", date: new Date(start - 9000).toUTCString(),
  });
  const resolver = new Resolver([]);
  await resolver.resolve(url, "src");
  vi.advanceTimersByTime(999);
  await resolver.resolve(url, "src");
  expect(get).toHaveBeenCalledTimes(1);
  vi.advanceTimersByTime(1);
  await resolver.resolve(url, "src");
  expect(get).toHaveBeenCalledTimes(2);
});

test.each([new Date(start - 61000).toUTCString(), "invalid"])(
  "does not cache stale or invalid Date %s",
  async (date) => {
    vi.useFakeTimers({ now: start, toFake: ["Date"] });
    const get = mock(200, undefined, undefined, { "cache-control": "max-age=60", date });
    const resolver = new Resolver([]);
    await resolver.resolve(url, "src");
    await resolver.resolve(url, "src");
    expect(get).toHaveBeenCalledTimes(2);
  },
);

test("Expires uses the origin Date so upstream age is subtracted only once", async () => {
  vi.useFakeTimers({ now: start, toFake: ["Date"] });
  const get = mock(200, undefined, undefined, {
    date: new Date(start - 7000).toUTCString(), expires: new Date(start + 3000).toUTCString(), age: "7",
  });
  const resolver = new Resolver([]);
  await resolver.resolve(url, "src");
  vi.advanceTimersByTime(2999);
  await resolver.resolve(url, "src");
  expect(get).toHaveBeenCalledTimes(1);
  vi.advanceTimersByTime(1);
  await resolver.resolve(url, "src");
  expect(get).toHaveBeenCalledTimes(2);
});

test.each([
  [1000, 0],
  [0, 1000],
  [500, 500],
])("max-age includes %i ms waiting for headers and %i ms receiving the body", async (headers, transfer) => {
  vi.useFakeTimers({ now: start, toFake: ["Date"] });
  const body = Readable.from(
    (async function* () {
      vi.advanceTimersByTime(transfer);
      yield Buffer.from(JSON.stringify(doc));
    })(),
  );
  const control = { "cache-control": "max-age=3", age: "2" };
  const get = mock().mockImplementationOnce(reply(200, body, undefined, control, headers));
  const resolver = new Resolver([]);
  await expect(resolver.resolve(url, "src")).resolves.toEqual(doc);
  await resolver.resolve(url, "src");
  expect(get).toHaveBeenCalledTimes(2);
});

test("a late cacheable response cannot repopulate the cache after a newer no-store response", async () => {
  const body = new PassThrough();
  const newer = { ...doc, redirect_uris: ["https://example.org/new"] };
  const current = { ...doc, redirect_uris: ["https://example.org/current"] };
  const get = mock(200, JSON.stringify(current))
    .mockImplementationOnce(reply(200, body))
    .mockImplementationOnce(reply(200, JSON.stringify(newer), undefined, { "cache-control": "no-store" }));
  const resolver = new Resolver([]);
  const older = resolver.resolve(url, "first");
  await expect(resolver.resolve(url, "second")).resolves.toEqual(newer);
  body.end(JSON.stringify(doc));
  await expect(older).resolves.toEqual(doc);
  await expect(resolver.resolve(url, "third")).resolves.toEqual(current);
  await expect(resolver.resolve(url, "fourth")).resolves.toEqual(current);
  expect(get).toHaveBeenCalledTimes(3);
});

test("a late failure cannot replace newer metadata with a negative entry", async () => {
  const body = new PassThrough();
  const get = mock().mockImplementationOnce(reply(200, body));
  const resolver = new Resolver([]);
  const older = resolver.resolve(url, "first");
  await expect(resolver.resolve(url, "second")).resolves.toEqual(doc);
  body.end("{}");
  await expect(older).rejects.toThrow(Denied);
  await expect(resolver.resolve(url, "third")).resolves.toEqual(doc);
  expect(get).toHaveBeenCalledTimes(2);
});

test("the latest failed lookup recovers after the negative cache expires", async () => {
  vi.useFakeTimers({ now: start, toFake: ["Date"] });
  const get = mock().mockImplementationOnce(reply(503));
  const resolver = new Resolver([]);
  await expect(resolver.resolve(url, "src")).rejects.toThrow(Denied);
  vi.advanceTimersByTime(14999);
  await expect(resolver.resolve(url, "src")).rejects.toThrow(Denied);
  vi.advanceTimersByTime(1);
  await expect(resolver.resolve(url, "src")).resolves.toEqual(doc);
  expect(get).toHaveBeenCalledTimes(2);
});
