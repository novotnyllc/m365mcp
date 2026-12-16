import { afterEach, expect, test, vi } from "vitest";
import dns from "node:dns/promises";
import https from "node:https";
import { Readable } from "node:stream";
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
function mock(statusCode = 200, body = JSON.stringify(doc), mime = "application/json", headers = {}) {
  vi.spyOn(dns, "lookup").mockResolvedValue([{ address: "8.8.8.8", family: 4 }] as never);
  return vi.spyOn(https, "get").mockImplementation(((options: https.RequestOptions, done: Function) => {
    const request = new EventEmitter();
    queueMicrotask(() => {
      if (statusCode === -1) return request.emit("error", Error("certificate mismatch"));
      if (!statusCode) return;
      done(Object.assign(Readable.from([Buffer.from(body)]), { statusCode, headers: { ...headers, "content-type": mime } }));
    });
    return request;
  }) as unknown as typeof https.get);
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
