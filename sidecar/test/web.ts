import http from "node:http";
import type { AddressInfo } from "node:net";
import { once } from "node:events";
import { afterEach, vi } from "vitest";
import { parseConfig } from "../src/config.ts";
import { challenge, random } from "../src/crypto/pkce.ts";
import { Entra } from "../src/entra/oauth-client.ts";
import { createApp, initialize } from "../src/http/server.ts";
import { now } from "../src/store/types.ts";
import { env, tid, oid } from "./fixtures.ts";
import { Memory } from "./memory.ts";

const servers: http.Server[] = [];
const agent = new http.Agent({ keepAlive: true, maxSockets: 32 });
afterEach(() => {
  for (const server of servers.splice(0)) {
    server.closeAllConnections();
    server.close();
  }
  vi.restoreAllMocks();
});
export async function listen(server: http.Server) {
  servers.push(server);
  server.listen(0, "127.0.0.1");
  await once(server, "listening");
  return "http://127.0.0.1:" + (server.address() as AddressInfo).port;
}
export const client = "https://client.example.org/app";
export const redirect = "https://other.example.org/oauth";
export const verifier = random();
export const params = {
  client_id: client,
  redirect_uri: redirect,
  code_challenge: challenge(verifier),
  code_challenge_method: "S256",
  response_type: "code",
  state: "clientState",
};
export const identity = {
  tid,
  oid,
  label: "<test@example.org>",
  issuer: "https://login.microsoftonline.com/" + tid + "/v2.0",
  access: "pre-consent",
  refresh: "initial-refresh",
  expires: now() + 3600,
};
export async function setup(extra: Record<string, string> = {}, historical = false) {
  const db = new Memory();
  const incoming: { headers: http.IncomingHttpHeaders; body: string; target: string }[] = [];
  const backend = async (target: string) =>
    listen(
      http.createServer(async (req, res) => {
        if (req.url?.startsWith("/.well-known")) {
          res.setHeader("Content-Type", "application/json");
          res.end(JSON.stringify({ scopes_supported: [target] }));
          return;
        }
        let body = "";
        for await (const part of req) body += part;
        incoming.push({ target, headers: req.headers, body });
        res.writeHead(200, {
          "Set-Cookie": "evil",
          "WWW-Authenticate": "bad",
          "Content-Type": "application/json",
        });
        res.end(JSON.stringify({ target }));
      }),
    );
  const read = await backend("read");
  const full = await backend("write");
  const c = parseConfig({
    ...env,
    ALLOWED_SCOPES: "read,write",
    PRESETS: JSON.stringify([
      { name: "Read-Only", origin: read },
      { name: "Full Access", origin: full },
    ]),
    ...extra,
  });
  if (historical) c.M365_LISTENER_DIGEST = undefined;
  const entra = new Entra(
    c,
    async () => {
      throw Error();
    },
    () => true,
    false,
  );
  const exchange = vi.spyOn(entra, "exchange").mockResolvedValue(identity);
  const refresh = vi
    .spyOn(entra, "refresh")
    .mockResolvedValue({ access: "delegated", refresh: "next", expires: now() + 3600 });
  const rt = await initialize(c, db, () => true, entra);
  const resolver = vi
    .spyOn(rt.resolver, "resolve")
    .mockResolvedValue({ client_id: client, redirect_uris: [redirect] });
  const logs: string[] = [];
  const base = await listen(createApp(c, Promise.resolve(rt), (line) => logs.push(line)));
  function call(
    path: string,
    body?: string | URLSearchParams,
    headers: Record<string, string> = {},
    method = body === undefined ? "GET" : "POST",
  ) {
    return new Promise<{ status: number; headers: http.IncomingHttpHeaders; body: string }>((resolve, reject) => {
      const req = http.request(
        base,
        {
          path,
          method,
          agent,
          headers: {
            Host: "mcp.example.com",
            ...(body !== undefined && {
              "Content-Type":
                body instanceof URLSearchParams ? "application/x-www-form-urlencoded" : "application/json",
            }),
            ...headers,
          },
        },
        async (res) => {
          let text = "";
          for await (const part of res) text += part;
          resolve({ status: res.statusCode!, headers: res.headers, body: text });
        },
      );
      req.on("error", reject);
      req.end(body?.toString());
    });
  }
  const authorize = async (scope?: string) => {
    const q = new URLSearchParams(params);
    if (scope !== undefined) q.set("scope", scope);
    const auth = await call("/authorize?" + q);
    return {
      cookie: auth.headers["set-cookie"]![0]!.split(";")[0]!,
      state: new URL(auth.headers.location!).searchParams.get("state")!,
      auth,
    };
  };
  const begin = async (scope?: string) => {
    const { cookie: initial, state } = await authorize(scope);
    const cb = await call("/callback?code=canary&state=" + state, undefined, { cookie: initial });
    const cookie = cb.headers["set-cookie"]![0]!.split(";")[0]!;
    const path = cb.headers.location!;
    const page = await call(path, undefined, { cookie });
    const csrf = /name="csrf" value="([^"]+)"/.exec(page.body)![1]!;
    const approve = (preset = "Read-Only", token = csrf) =>
      call(path, new URLSearchParams({ csrf: token, preset, decision: "approve" }), { cookie });
    return { cb, page, approve, cookie };
  };
  const login = async (preset?: string) => {
    const result = await (await begin()).approve(preset);
    const code = new URL(result.headers.location!).searchParams.get("code")!;
    const response = await call(
      "/token",
      new URLSearchParams({
        grant_type: "authorization_code",
        code,
        client_id: client,
        redirect_uri: redirect,
        code_verifier: verifier,
      }),
    );
    return JSON.parse(response.body) as { access_token: string; refresh_token: string; scope: string };
  };
  return { db, rt, c, base, logs, incoming, call, authorize, begin, login, exchange, refresh, resolver };
}
