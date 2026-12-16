import http, { type IncomingMessage, type ServerResponse } from "node:http";
import { isIP } from "node:net";
import { setTimeout as delay } from "node:timers/promises";
import type { Config } from "../config.ts";
import type { Entra } from "../entra/oauth-client.ts";
import { allowedClient, RateLimit, Resolver } from "../cimd/resolver.ts";
import { Grants } from "../store/grants.ts";
import { Denied, InvalidScope, type Identity, type Store, now, Unavailable } from "../store/types.ts";
import { log } from "../logger.ts";
import { HttpError, json, unique } from "./request.ts";
import { oauth } from "./oauth-routes.ts";
import { attachment, proxy } from "./proxy.ts";
import { policyVersion, resolveSelection, verifyListeners } from "../permissions.ts";
import { page } from "./consent-page.ts";

export async function discover(c: Config) {
  const scopes = new Map<string, string[]>();
  await Promise.all(
    c.PRESETS.map(async (preset) => {
      if (c.ENTRA_SCOPES) {
        scopes.set(preset.name, c.ENTRA_SCOPES);
        return;
      }
      const deadline = Date.now() + 30000;
      while (Date.now() < deadline) {
        const response = await fetch(preset.origin + "/.well-known/oauth-authorization-server", {
          redirect: "error",
          signal: AbortSignal.timeout(Math.max(1, deadline - Date.now())),
        }).catch(() => undefined);
        if (response?.ok) {
          const { scopes_supported: list } = (await response.json()) as { scopes_supported: unknown };
          if (
            !Array.isArray(list) ||
            !list.length ||
            new Set(list).size !== list.length ||
            list.some((s) => !c.ALLOWED_SCOPES.includes(s))
          )
            throw new Denied();
          scopes.set(preset.name, list);
          return;
        }
        if (response && response.status < 500) throw new Denied();
        await response?.body?.cancel();
        await delay(500);
      }
      throw new Unavailable();
    }),
  );
  verifyListeners(c, scopes);
  return scopes;
}
export async function initialize(c: Config, db: Store, allowed: (user: Identity) => boolean, entra: Entra) {
  const scopes = await discover(c);
  // Shed new work at ingress so an in-flight replay can still revoke the grant.
  let second = now(),
    operations = 0;
  function budget(cost = 0) {
    if (second !== now()) {
      second = now();
      operations = 0;
    }
    operations += cost;
    return operations;
  }
  const store: Store = {
    read(pk, id) {
      budget(1);
      return db.read(pk, id);
    },
    batch(pk, changes) {
      budget(changes.length);
      return db.batch(pk, changes);
    },
    children(pk) {
      budget(1);
      return db.children(pk);
    },
    list(tid, oid) {
      budget(1);
      return db.list(tid, oid);
    },
  };
  const clientAllowed = (id: string) =>
    id.startsWith("https:") ? allowedClient(c.ALLOWED_CIMD_CLIENTS, id) : c.ALLOW_DCR;
  const grants = new Grants(
    c,
    store,
    (user) => {
      if (!allowed(user) || !clientAllowed(user.client_id)) return false;
      if (!("preset" in user)) return user.policy === policyVersion(c, scopes);
      if ("type" in user && user.type === "consent") return true;
      const current = resolveSelection(c, scopes, user.preset)?.scopes;
      return !!current && user.scopes.length === current.length && current.every((s) => user.scopes.includes(s));
    },
    (grant, refresh) => entra.refresh(grant, refresh, grant.scopes),
  );
  return {
    c,
    scopes,
    grants,
    clientAllowed,
    entra,
    budget,
    resolver: new Resolver(c.ALLOWED_CIMD_CLIENTS),
    sessions: new RateLimit(),
    pending: new Map<string, number>(),
    bufferedBytes: 0,
  };
}
export type Runtime = Awaited<ReturnType<typeof initialize>>;

function source(req: IncomingMessage, c: Config) {
  if (c.TRUSTED_PROXY_MODE !== "none") {
    const ip =
      c.TRUSTED_PROXY_MODE === "aca"
        ? req.headersDistinct["x-forwarded-for"]?.at(-1)?.split(",").at(-1)?.trim()
        : req.headers["cf-connecting-ip"];
    if (typeof ip !== "string" || !isIP(ip)) throw new HttpError(400);
    return ip;
  }
  return req.socket.remoteAddress ?? "unknown";
}
function validate(req: IncomingMessage, c: Config) {
  if (
    !req.headers.host ||
    !c.ALLOWED_HOSTS.includes(req.headers.host) ||
    [
      "host",
      "authorization",
      "cookie",
      "content-type",
      "content-length",
      "transfer-encoding",
      "cf-connecting-ip",
    ].some((h) => (req.headersDistinct[h]?.length ?? 0) > 1) ||
    (req.headers["content-length"] && req.headers["transfer-encoding"]) ||
    (req.method === "GET" && (req.headers["transfer-encoding"] || Number(req.headers["content-length"]) > 0))
  )
    throw new HttpError(400);
}
export function createApp(c: Config, ready: Promise<Runtime>, write?: (line: string) => void) {
  let rt: Runtime | undefined;
  void ready.then(
    (value) => {
      rt = value;
    },
    () => {},
  );
  const requests = new RateLimit();
  const flows = new RateLimit();
  async function dispatch(req: IncomingMessage, res: ServerResponse, path: string, query: string) {
    validate(req, c);
    if (req.method === "GET" && (path === "/healthz" || path === "/readyz")) {
      res.writeHead(path === "/healthz" || rt ? 200 : 503);
      res.end();
      return;
    }
    if (!rt) throw new HttpError(503);
    const ip = source(req, c);
    if (!requests.take(ip, 600, 12000)) throw new HttpError(429);
    const used = rt.budget();
    if (used >= 60 && path !== "/revoke") throw new HttpError(429);
    if (req.method === "POST" && path === "/mcp") return proxy(req, res, rt);
    const route = c.PASSTHROUGH.find((r) => r.path === path);
    if (route && req.method === "GET") return attachment(route, query, res);
    if (["/authorize", "/register", "/callback"].includes(path) && (used >= 40 || !flows.take(ip, 60, 600)))
      throw new HttpError(429);
    return oauth(req, res, path, unique(new URLSearchParams(query)), rt, ip);
  }
  const server = http.createServer(
    { headersTimeout: 10000, requestTimeout: 30000, connectionsCheckingInterval: 1000 },
    (req, res) => {
      const target = req.url ?? "";
      const separator = target.indexOf("?");
      const path = separator < 0 ? target : target.slice(0, separator);
      const query = separator < 0 ? "" : target.slice(separator + 1);
      res.setHeader("Cache-Control", "no-store");
      res.setHeader("Referrer-Policy", "no-referrer");
      res.setHeader("X-Content-Type-Options", "nosniff");
      res.on("finish", () => log({ status: res.statusCode }, write));
      dispatch(req, res, path, query).catch((error) => {
        if (res.headersSent) return res.destroy();
        const status =
          error instanceof HttpError
            ? error.status
            : error instanceof InvalidScope
              ? 400
              : error instanceof Denied
                ? path === "/mcp"
                  ? 401
                  : path === "/callback"
                    ? 403
                    : 400
                : error instanceof Unavailable
                  ? 503
                  : 502;
        if (!req.complete || !req.readableEnded || status === 413) {
          res.setHeader("Connection", "close");
          res.once("finish", () => req.socket.destroy());
        }
        if (
          (status === 400 || status === 403) &&
          (path === "/authorize" || path === "/callback" || path.startsWith("/consent/")) &&
          req.headers.accept?.split(",").some((type) => type.split(";")[0]?.trim() === "text/html")
        ) {
          return page(
            res,
            "<h1>Start a new connection</h1><p>This request could not be completed. Close this window and start again from the app you trust. Choose at least one permission before approving.</p>",
            false,
            status,
          );
        }
        if (status === 401)
          res.setHeader(
            "WWW-Authenticate",
            'Bearer resource_metadata="' + c.PUBLIC_BASE_URL + '/.well-known/oauth-protected-resource"',
          );
        const code =
          error instanceof InvalidScope
            ? "invalid_scope"
            : status === 400 && path === "/token" && error instanceof Denied
              ? "invalid_grant"
              : status === 401
                ? "invalid_token"
                : status >= 500
                  ? "temporarily_unavailable"
                  : "invalid_request";
        json(res, status, { error: code });
      });
    },
  );
  server.on("connect", (_req, socket) => socket.destroy());
  server.on("upgrade", (_req, socket) => socket.destroy());
  return server;
}
