import { EventEmitter } from "node:events";
import http from "node:http";
import https from "node:https";
import dns from "node:dns/promises";
import net from "node:net";
import { expect, test, vi } from "vitest";
import { installActions } from "../../sidecar/src/http/action-routes.ts";
import { pinned } from "../../sidecar/test/compact-fixture.ts";
import { setup, listen } from "../../sidecar/test/web.ts";
import { smoke } from "../smoke-live.ts";

const publicOrigin = "https://mcp.example.com";
const fqdn = "proxy.env.eastus.azurecontainerapps.io";
const args = ["--url", publicOrigin, "--aca-fqdn", fqdn];
const traversal = "/attachment/../mcp";
const bearer = `Bearer resource_metadata="${publicOrigin}/.well-known/oauth-protected-resource"`;

async function local({
  normalize = false,
  override,
  portError = "ECONNREFUSED",
}: {
  normalize?: boolean;
  override?: { path: string; respond: http.RequestListener };
  portError?: string | null;
} = {}) {
  const fixture = override && (await listen(http.createServer(override.respond)));
  const origin = await listen(http.createServer((_req, res) => res.writeHead(404).end()));
  const { base, db, rt } = await setup({ ...pinned, PASSTHROUGH: JSON.stringify([{ path: "/attachment", origins: [origin] }]) });
  installActions(rt);
  const paths: string[] = [];
  const ports: number[] = [];
  vi.spyOn(https, "request").mockImplementation(((
    options: https.RequestOptions,
    cb: (r: http.IncomingMessage) => void,
  ) => {
    expect(options.hostname).toBe("mcp.example.com");
    expect(options.rejectUnauthorized).toBe(true);
    paths.push(options.path!);
    if (options.path === traversal) {
      expect(options.method).toBe("POST");
      expect(options.headers).toBeUndefined();
      expect(options.auth).toBeUndefined();
    }
    const path = normalize && options.path === traversal ? "/mcp" : options.path;
    return http.request(
      fixture && options.path?.split("?")[0] === override?.path ? fixture : base,
      { method: options.method, path, headers: { Host: "mcp.example.com" } },
      cb,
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
  expect(paths.some(p=>p.startsWith("/actions/"))).toBe(true);
  expect(ports.sort()).toEqual([3000, 3001]);
  expect(db.calls).toBe(0);
});
test("accepts the sidecar MCP challenge if the anonymous traversal target is normalized", async () => {
  const { paths, ports, db } = await local({ normalize: true });
  await smoke(args);
  expect(paths.filter((path) => path === traversal || path === "/mcp")).toEqual(["/mcp", "/mcp", traversal]);
  expect(ports.sort()).toEqual([3000, 3001]);
  expect(db.calls).toBe(0);
});
test.each([400, 404])("accepts direct anonymous traversal rejection with %s", async (status) => {
  let request;
  await local({
    override: {
      path: traversal,
      respond: async (req, res) => {
        let body = "";
        for await (const chunk of req) body += chunk;
        request = { body, authorization: req.headers.authorization, cookie: req.headers.cookie };
        res.writeHead(status).end();
      },
    },
  });
  await smoke(args);
  expect(request).toStrictEqual({ body: "", authorization: undefined, cookie: undefined });
});

function challengeReply(status: number, changes: http.OutgoingHttpHeaders, body = '{"error":"invalid_token"}') {
  return (_req: http.IncomingMessage, res: http.ServerResponse) => {
    const headers = {
      "www-authenticate": bearer,
      "content-type": "application/json",
      "cache-control": "no-store",
      "x-content-type-options": "nosniff",
      ...changes,
    };
    for (const [key, value] of Object.entries(headers)) if (value !== undefined) res.setHeader(key, value);
    res.writeHead(status).end(body);
  };
}
test.each<[string, number, http.OutgoingHttpHeaders, string?]>([
  ["success", 200, {}],
  ["redirect", 307, { location: "/mcp" }],
  ["generic denial", 403, {}],
  ["missing challenge", 401, { "www-authenticate": undefined }],
  ["foreign origin", 401, { "www-authenticate": bearer.replace(publicOrigin, "https://other.example.com") }],
  ["multiple challenges", 401, { "www-authenticate": [bearer, bearer] }],
  ["additional scheme", 401, { "www-authenticate": bearer + ', Basic realm="other"' }],
  ["non-JSON response", 401, { "content-type": "text/html" }],
  ["missing no-store", 401, { "cache-control": undefined }],
  ["missing nosniff", 401, { "x-content-type-options": undefined }],
  ["cookie", 401, { "set-cookie": "session=example" }],
  ["location", 401, { location: "/mcp" }],
  ["refresh", 401, { refresh: "0;url=/mcp" }],
  ["attachment", 401, { "content-disposition": "attachment" }],
  ["attachment error", 404, { "content-disposition": "attachment" }],
  ["empty body", 401, {}, ""],
  ["incorrect error", 401, {}, '{"error":"invalid_request"}'],
  ["extended JSON", 401, {}, '{"error":"invalid_token","data":"extra"}'],
  ["duplicate JSON property", 401, {}, '{"error":"other","error":"invalid_token"}'],
])("rejects a traversal response with %s", async (_label, status, headers, body) => {
  const { ports } = await local({ override: { path: traversal, respond: challengeReply(status, headers, body) } });
  await expect(smoke(args)).rejects.toThrow(/traversal/);
  expect(ports).toEqual([]);
});
test("checks the independent MCP challenge before accepting a matching traversal response", async () => {
  const { paths } = await local({
    normalize: true,
    override: { path: "/mcp", respond: challengeReply(401, {}, '{"error":"other"}') },
  });
  await expect(smoke(args)).rejects.toThrow(/MCP challenge/);
  expect(paths).not.toContain(traversal);
});
test("rejects a legacy stream probe routed to an unknown path", async () => {
  await local({
    override: {
      path: "/mcp",
      respond: (req, res) => req.method === "POST" ? challengeReply(401, {})(req, res) : res.writeHead(404).end(),
    },
  });
  await expect(smoke(args)).rejects.toThrow(/MCP stream/);
});
test.each(["/smoke-unknown", "/attachment"])(
  "the MCP challenge cannot substitute for a 404 on %s",
  async (path) => {
    await local({ override: { path, respond: challengeReply(401, {}) } });
    await expect(smoke(args)).rejects.toThrow(/Unknown route|attachment isolation/);
  },
);
test.each([null, "ENETUNREACH", "EPERM"])("open or inconclusive TCP probe %s fails", async (error) => {
  await local({ portError: error });
  await expect(smoke(args)).rejects.toThrow();
});
test("missing isolation headers fail smoke", async () => {
  await local({
    override: {
      path: "/attachment",
      respond: (_req, res) =>
        res.writeHead(404, { "Content-Disposition": "attachment", "X-Content-Type-Options": "nosniff" }).end(),
    },
  });
  await expect(smoke(args)).rejects.toThrow(/attachment isolation/);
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
