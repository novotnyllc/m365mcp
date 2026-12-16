import type { DispatchServices } from "../dispatch.ts";
import http, { type IncomingMessage, type ServerResponse } from "node:http";
import { isIP } from "node:net";
import { setTimeout as delay } from "node:timers/promises";
import type { Config } from "../config.ts";
import type { Entra } from "../entra/oauth-client.ts";
import { allowedClient, RateLimit, Resolver } from "../cimd/resolver.ts";
import { Grants } from "../store/grants.ts";
import { Denied, InvalidScope, type Identity, type Store, now, ReplayDenied, Unavailable } from "../store/types.ts";
import { logResponse, mark } from "../logger.ts";
import { acceptsHtml, HttpError, json, unique } from "./request.ts";
import { actionRoute } from "./action-routes.ts";
import { oauth } from "./oauth-routes.ts";
import { attachment, proxy } from "./proxy.ts";
import { policyVersion, resolveSelection, verifyListeners } from "../permissions.ts";
import { page } from "./consent-page.ts";
import { verify } from "../crypto/tokens.ts";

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
      if (c.M365_LISTENER_DIGEST && user.preset.startsWith("p1.") &&
          (!("type" in user) || user.type === "code")) return false;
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
    callbacks: new RateLimit(),
    requests: new RateLimit(),
    reserved: new RateLimit(),
    sessions: new RateLimit(),
    pending: new Map<string, number>(),
    services: {} as DispatchServices,
    bufferedBytes: 0,
  };
}
export type Runtime = Awaited<ReturnType<typeof initialize>>;

// Use the network prefix for IPv6 so privacy addresses share one quota.
function sourceKey(ip: string) {
  if (isIP(ip) === 4) return ip;
  if (isIP(ip) !== 6 || ip.includes("%")) throw new HttpError(400);
  const host = new URL("http://[" + ip + "]").hostname.slice(1, -1);
  const [left, right] = host.split("::");
  const head = left ? left.split(":") : [];
  const tail = right ? right.split(":") : [];
  const words = [...head, ...Array<string>(8 - head.length - tail.length).fill("0"), ...tail];
  if (words.slice(0, 6).join(":") === "0:0:0:0:0:ffff") {
    return words.slice(6).flatMap(s => [parseInt(s, 16) >> 8, parseInt(s, 16) & 255]).join(".");
  }
  return words.slice(0, 4).join(":") + "::/64";
}
function source(req: IncomingMessage, c: Config) {
  if (c.TRUSTED_PROXY_MODE !== "none") {
    const ip =
      c.TRUSTED_PROXY_MODE === "aca"
        ? req.headersDistinct["x-forwarded-for"]?.at(-1)?.split(",").at(-1)?.trim()
        : req.headers["cf-connecting-ip"];
    if (typeof ip !== "string") throw new HttpError(400);
    return sourceKey(ip);
  }
  return req.socket.remoteAddress ? sourceKey(req.socket.remoteAddress) : "unknown";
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
  const downloads = new RateLimit();
  const flows = new RateLimit();
  // Bound work before parsing any overflow query, cookie, form or bearer.
  // Keep each route independent so a busy token endpoint cannot block revocation.
  const admission = new Map(
    ["POST /mcp", "POST /token", "POST /revoke", "GET /callback", "GET /consent", "POST /consent"]
      .map(route => [route, new RateLimit()] as const),
  );
  async function dispatch(req: IncomingMessage, res: ServerResponse, path: string, query: string) {
    validate(req, c);
    if (req.method === "GET" && (path === "/healthz" || path === "/readyz")) {
      res.writeHead(path === "/healthz" || rt ? 200 : 503);
      res.end();
      return;
    }
    if (!rt) throw new HttpError(503);
    const ip = source(req, c);
    const overflow = !rt.requests.take(ip, 600, 12000);
    // A full public bucket must not prevent locally verifiable credentials
    // from reaching the normal authorization and revocation checks.
    if (overflow) {
      const route = /^\/consent\/[\w-]{22}$/.test(path) ? "/consent" : path;
      if (path === "/consent" || !admission.get(req.method + " " + route)?.take(ip, 240, 6000))
        throw new HttpError(429);
      if (req.method === "POST" && path === "/mcp") {
        const bearer = /^Bearer ([\w-]{86})$/i.exec(req.headers.authorization ?? "")?.[1];
        if (!bearer || !verify(c, "access", bearer) || !rt.reserved.take(ip, 120, 3000)) throw new HttpError(429);
      }
    }
    // A legacy client may probe for server-initiated SSE after initialization.
    // This resource only supports POST. Never consume credentials on a probe.
    if (c.M365_LISTENER_DIGEST && path === "/mcp" && (req.method === "GET" || req.method === "DELETE")) {
      if ((req.headersDistinct.origin?.length ?? 0) > 1 ||
          (req.headers.origin !== undefined && req.headers.origin !== c.PUBLIC_BASE_URL))
        throw new HttpError(403);
      if (req.headers["transfer-encoding"] || Number(req.headers["content-length"]) > 0)
        throw new HttpError(400);
      res.writeHead(405, { Allow: "POST" });
      res.end();
      return;
    }
    const used = rt.budget();
    if (used >= 60 && path !== "/revoke") throw new HttpError(429);
    if (req.method === "POST" && path === "/mcp") return proxy(req, res, rt);
    const route = c.PASSTHROUGH.find((r) => r.path === path);
    if (route && req.method === "GET") {
      if (!downloads.take(ip, 15, 60)) throw new HttpError(429);
      return attachment(route, query, res);
    }
    if (["/authorize", "/register"].includes(path) && (used >= 40 || !flows.take(ip, 60, 600)))
      throw new HttpError(429);
    const params = unique(new URLSearchParams(query));
    if (c.M365_LISTENER_DIGEST && (path.startsWith("/actions/") ||
        (path === "/callback" && params.get("state")?.startsWith("action.")))) {
      if (used >= 40 || !flows.take(ip, 60, 600)) throw new HttpError(429);
      return actionRoute(req, res, path, params, rt);
    }
    return oauth(req, res, path, params, rt, ip, overflow);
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
      res.on("finish", () => logResponse(res, write));
      dispatch(req, res, path, query).catch((error) => {
        if (res.headersSent) return res.destroy();
        if (error instanceof ReplayDenied) mark(res, "replay_revoked");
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
          acceptsHtml(req)
        ) {
          return page(
            res,
            "<h1>Start a new connection</h1><p>This request expired or could not be verified. Close this window and start again from the app you trust.</p>",
            false,
            status,
          );
        }
        if (status === 401)
          res.setHeader(
            "WWW-Authenticate",
            'Bearer resource_metadata="' + c.PUBLIC_BASE_URL + '/.well-known/oauth-protected-resource"',
          );
        if (status === 403 && path === "/mcp")
          res.setHeader("WWW-Authenticate", 'Bearer error="insufficient_scope"');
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
        json(res, status, { error: status === 403 && path === "/mcp" ? "insufficient_scope" : code });
      });
    },
  );
  server.on("connect", (_req, socket) => socket.destroy());
  server.on("upgrade", (_req, socket) => socket.destroy());
  return server;
}
