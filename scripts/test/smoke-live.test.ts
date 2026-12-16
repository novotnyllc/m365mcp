import { EventEmitter } from "node:events";
import http from "node:http";
import https from "node:https";
import dns from "node:dns/promises";
import net from "node:net";
import { expect, test, vi } from "vitest";
import { setup, listen } from "../../sidecar/test/web.ts";
import { smoke } from "../smoke-live.ts";

const publicOrigin = "https://mcp.example.com";
const fqdn = "proxy.env.eastus.azurecontainerapps.io";
const args = ["--url", publicOrigin, "--aca-fqdn", fqdn];

async function local(deceptive = false, portError: string | null = "ECONNREFUSED") {
  const origin = await listen(http.createServer((_req, res) => res.writeHead(404).end()));
  const { base, db } = await setup({ PASSTHROUGH: JSON.stringify([{ path: "/attachment", origins: [origin] }]) });
  const paths: string[] = [];
  const ports: number[] = [];
  vi.spyOn(https, "request").mockImplementation(((
    options: https.RequestOptions,
    cb: (r: http.IncomingMessage) => void,
  ) => {
    expect(options.hostname).toBe("mcp.example.com");
    expect(options.rejectUnauthorized).toBe(true);
    paths.push(options.path!);
    return http.request(
      base,
      { method: options.method, path: options.path, headers: { Host: "mcp.example.com" } },
      (response) => {
        if (deceptive) delete response.headers["content-security-policy"];
        cb(response);
      },
    );
  }) as unknown as typeof https.request);
  vi.spyOn(dns, "lookup").mockImplementation((async (host: string) => {
    expect(host).toBe(fqdn);
    return [{ address: "192.0.2.5", family: 4 }];
  }) as unknown as typeof dns.lookup);
  vi.spyOn(net, "connect").mockImplementation(((options: net.TcpNetConnectOpts) => {
    expect(options.host).toBe("192.0.2.5");
    ports.push(options.port);
    const socket = Object.assign(new EventEmitter(), { destroy: vi.fn() });
    queueMicrotask(() => (portError ? socket.emit("error", { code: portError }) : socket.emit("connect")));
    return socket;
  }) as unknown as typeof net.connect);
  return { paths, ports, db };
}
test("verifies the local sidecar without OAuth or data access and preserves raw traversal", async () => {
  const { paths, ports, db } = await local();
  await smoke(args);
  expect(paths).toContain("/attachment/../mcp");
  expect(ports.sort()).toEqual([3000, 3001]);
  expect(db.calls).toBe(0);
});
test.each([null, "ENETUNREACH", "EPERM"])("open or inconclusive TCP probe %s fails", async (error) => {
  await local(false, error);
  await expect(smoke(args)).rejects.toThrow();
});
test("missing isolation headers fail smoke", async () => {
  await local(true);
  await expect(smoke(args)).rejects.toThrow();
});
test.each([
  ["--url", "http://mcp.example.com"],
  ["--url", publicOrigin],
  ["--url", publicOrigin, "--aca-fqdn", "other.org"],
  ["--url", publicOrigin + "/?code=canary", "--aca-fqdn", fqdn],
])("reject invalid hosts before network access %#", async (...values) => {
  const request = vi.spyOn(https, "request").mockImplementation(() => {
    throw Error();
  });
  await expect(smoke(values)).rejects.toThrow();
  expect(request).not.toHaveBeenCalled();
});
