import type { IncomingMessage, ServerResponse } from "node:http";
import type { Config } from "../config.ts";
import { equal, random } from "../crypto/pkce.ts";
import { digest, issue, verify, encode, decode, type Token } from "../crypto/tokens.ts";
import { Denied, type Approval, type Credentials, type RequestBinding } from "../store/types.ts";
import { Interaction } from "../entra/oauth-client.ts";
import { choices, parseScope, policyVersion, resolveSelection, scopeMask, selection } from "../permissions.ts";
import { consentPage, page } from "./consent-page.ts";
import { acceptsHtml, form, get, HttpError, json, parse, read } from "./request.ts";
import type { Runtime } from "./server.ts";
import { mark } from "../logger.ts";

interface State {
  binding: RequestBinding;
  txn: string;
  cookieHash: string;
  verifier: string;
  nonce: string;
  policy: string;
  approved?: Pick<Approval, "tid" | "oid" | "preset">;
}
function redirect(res: ServerResponse, location: string, status = 302) {
  res.writeHead(status, { Location: location });
  res.end();
}
function cookieName(id: string) {
  return "__Host-txn-" + id;
}
function limitTransactions(req: IncomingMessage, res: ServerResponse) {
  const names = (req.headers.cookie ?? "").split(/;\s*/)
    .map(pair => /^(__Host-txn-[\w-]{22})=/.exec(pair)?.[1])
    .filter((name): name is string => !!name);
  for (const name of names.slice(0, -7)) {
    res.appendHeader("Set-Cookie", name + "=; Path=/; Max-Age=0; Secure; HttpOnly; SameSite=Lax");
  }
}
function transaction(req: IncomingMessage, c: Config, id: string, signedIn: boolean) {
  const prefix = cookieName(id) + "=";
  const found = req.headers.cookie?.split(/;\s*/).filter((c) => c.startsWith(prefix));
  if (found?.length !== 1) throw new HttpError(400);
  const value = found[0]!.slice(prefix.length);
  const cookie = verify(c, "txn_cookie", signedIn ? decode<string>(c, "consent", value) : value);
  if (!cookie || cookie.id !== id) throw new HttpError(400);
  return cookie;
}
function validRedirect(c: Config, uri: string) {
  const parsed = URL.parse(uri);
  if (
    !parsed ||
    parsed.username ||
    parsed.password ||
    parsed.port === "0" ||
    uri.includes("#") ||
    parsed.href !== uri ||
    ["code", "state", "iss", "error"].some((key) => parsed.searchParams.has(key))
  )
    return false;
  return (
    parsed.protocol === "https:" ||
    (parsed.protocol === "http:" && ["127.0.0.1", "[::1]", "localhost"].includes(parsed.hostname)) ||
    c.PRIVATE_REDIRECT_SCHEMES.includes(parsed.protocol.slice(0, -1))
  );
}
function matchesCimdRedirect(registered: string[], uri: string) {
  if (registered.includes(uri)) return true;
  // validRedirect already checked canonical spelling. Only the runtime port may differ.
  const target = new URL(uri);
  if (target.protocol !== "http:" || !target.port || !["127.0.0.1", "[::1]"].includes(target.hostname))
    return false;
  target.port = "";
  return registered.includes(target.href);
}
function start(
  res: ServerResponse,
  rt: Runtime,
  cookie: Token,
  binding: RequestBinding,
  approved?: Approval,
  claims?: string,
) {
  const { url, verifier, nonce } = rt.entra.authorize(approved?.scopes, claims);
  const state: State = {
    binding,
    txn: cookie.id,
    cookieHash: digest(cookie.raw),
    verifier,
    nonce,
    policy: policyVersion(rt.c, rt.scopes),
  };
  // The versioned preset commits to the scope set. Don't duplicate it or the client binding in state.
  if (approved) {
    const { tid, oid, preset } = approved;
    state.approved = { tid, oid, preset };
  }
  url.searchParams.set("state", encode(rt.c, "state", state, 600));
  if (!approved)
    res.appendHeader(
      "Set-Cookie",
      cookieName(cookie.id) + "=" + cookie.raw + "; Path=/; Max-Age=600; Secure; HttpOnly; SameSite=Lax",
    );
  redirect(res, url.href);
}
function respond(
  res: ServerResponse,
  rt: Runtime,
  txn: string,
  binding: RequestBinding,
  response: URLSearchParams,
) {
  // Serialize only the new parameters so the approved query keeps its exact spelling.
  if (binding.state !== undefined) response.append("state", binding.state);
  response.append("iss", rt.c.PUBLIC_BASE_URL);
  const separator = binding.redirect_uri.includes("?") ? "&" : "?";
  res.setHeader("Set-Cookie", cookieName(txn) + "=; Path=/; Max-Age=0; Secure; HttpOnly; SameSite=Lax");
  redirect(res, binding.redirect_uri + separator + response);
}
async function finish(
  res: ServerResponse,
  rt: Runtime,
  txn: string,
  approval: Approval,
  credentials: Credentials,
) {
  const code = await rt.grants.code(approval, credentials);
  respond(res, rt, txn, approval, new URLSearchParams({ code }));
}
function checkResource(params: URLSearchParams, resource: string) {
  if (params.has("resource") && params.get("resource") !== resource) throw new HttpError(400);
}
export async function oauth(
  req: IncomingMessage,
  res: ServerResponse,
  path: string,
  q: URLSearchParams,
  rt: Runtime,
  source: string,
  overflow: boolean,
) {
  const { c, grants, entra, scopes } = rt;
  const base = c.PUBLIC_BASE_URL,
    resource = base + "/mcp";
  const route = req.method + " " + path;
  const supported = [...new Set([...scopes.values()].flat())];
  if (
    route === "GET /.well-known/oauth-protected-resource" ||
    route === "GET /.well-known/oauth-protected-resource/mcp"
  ) {
    return json(res, 200, {
      resource,
      authorization_servers: [base],
      scopes_supported: supported,
      bearer_methods_supported: ["header"],
    });
  }
  if (route === "GET /.well-known/oauth-authorization-server") {
    return json(res, 200, {
      issuer: base,
      authorization_endpoint: base + "/authorize",
      token_endpoint: base + "/token",
      revocation_endpoint: base + "/revoke",
      registration_endpoint: c.ALLOW_DCR ? base + "/register" : undefined,
      response_types_supported: ["code"],
      grant_types_supported: ["authorization_code", "refresh_token"],
      token_endpoint_auth_methods_supported: ["none"],
      revocation_endpoint_auth_methods_supported: ["none"],
      code_challenge_methods_supported: ["S256"],
      scopes_supported: supported,
      client_id_metadata_document_supported: true,
      authorization_response_iss_parameter_supported: true,
    });
  }
  if (route === "POST /register" && c.ALLOW_DCR) {
    const doc = parse(await read(req, 16384, "application/json"));
    const uris: unknown = doc?.redirect_uris;
    if (
      !Array.isArray(uris) ||
      !uris.length ||
      !uris.every((u) => typeof u === "string" && validRedirect(c, u)) ||
      JSON.stringify(uris).length > 2048 ||
      (doc.token_endpoint_auth_method ?? "none") !== "none"
    )
      throw new HttpError(400);
    return json(res, 201, {
      client_id: encode(c, "registration", uris, 86400),
      redirect_uris: uris,
      token_endpoint_auth_method: "none",
    });
  }
  if (route === "GET /authorize") {
    checkResource(q, resource);
    const client_id = get(q, "client_id"),
      redirect_uri = get(q, "redirect_uri"),
      challenge = get(q, "code_challenge");
    if (
      q.get("response_type") !== "code" ||
      q.get("code_challenge_method") !== "S256" ||
      !/^[\w-]{43}$/.test(challenge) ||
      !validRedirect(c, redirect_uri)
    )
      throw new HttpError(400);
    const requested = scopeMask(parseScope(q.get("scope"), supported), supported);
    if (requested) choices(c, scopes, requested);
    const matches =
      c.ALLOW_DCR && !client_id.startsWith("https:")
        ? decode<string[]>(c, "registration", client_id).includes(redirect_uri)
        : matchesCimdRedirect((await rt.resolver.resolve(client_id, source)).redirect_uris, redirect_uri);
    if (!matches) throw new HttpError(400);
    limitTransactions(req, res);
    return start(res, rt, issue(c, "txn_cookie"), {
      client_id,
      redirect_uri,
      challenge,
      requested,
      state: q.get("state") ?? undefined,
    });
  }
  if (route === "GET /callback") {
    if (!overflow && q.get("admin_consent") === "True")
      return page(
        res,
        "<h1>Admin consent returned</h1><p>Close this window and verify the permissions in Microsoft Entra.</p>",
      );
    const state = decode<State>(c, "state", get(q, "state"));
    const cookie = transaction(req, c, state.txn, !!state.approved);
    if (!equal(state.cookieHash, digest(cookie.raw))) throw new HttpError(400);
    if (!rt.clientAllowed(state.binding.client_id) || state.policy !== policyVersion(c, scopes))
      throw new Denied();
    // Reserve capacity for an in-progress sign-in. Unbound callbacks never
    // consume this allowance and remain subject to the ingress request limit.
    if (rt.budget() >= 40 || !rt.callbacks.take(source, 60, 600)) throw new HttpError(429);
    if (q.has("error")) {
      if (q.has("code") || q.get("error") !== "access_denied") throw new HttpError(400);
      return respond(res, rt, cookie.id, state.binding, new URLSearchParams({ error: "access_denied" }));
    }
    let approved: Approval | undefined;
    if (state.approved) {
      const { tid, oid, preset } = state.approved;
      const selected = resolveSelection(c, scopes, preset)?.scopes;
      if (!selected) throw new Denied();
      approved = { ...state.binding, tid, oid, preset, scopes: selected };
      if (!grants.allowed(approved)) throw new Denied();
    }
    const data = await entra.exchange(get(q, "code"), state.verifier, state.nonce, q.get("iss"), approved?.scopes);
    const { tid, oid, label, refresh } = data;
    if (approved) {
      if (tid !== approved.tid || oid !== approved.oid) throw new Denied();
      if (!(await grants.completeInteraction(cookie, approved))) throw new HttpError(400);
      return finish(res, rt, cookie.id, approved, { access: data.access, refresh, expires: data.expires });
    }
    await grants.saveConsent(cookie, {
      ...state.binding,
      policy: state.policy,
      tid,
      oid,
      label,
      refresh,
      csrf: random(),
    });
    // Only the signed-in browser may access the consent partition.
    const proof = encode(c, "consent", cookie.raw, 600);
    res.setHeader(
      "Set-Cookie",
      cookieName(cookie.id) + "=" + proof + "; Path=/; Max-Age=600; Secure; HttpOnly; SameSite=Lax",
    );
    return redirect(res, "/consent/" + cookie.id, 303);
  }
  const txn = /^\/consent\/([\w-]{22})$/.exec(path)?.[1];
  if (txn && (req.method === "GET" || req.method === "POST")) {
    const cookie = transaction(req, c, txn, true);
    if (overflow && !rt.reserved.take(source, 120, 3000)) throw new HttpError(429);
    if (req.method === "POST" && req.headers.origin && req.headers.origin !== base) throw new HttpError(400);
    const body = req.method === "POST" ? await form(req) : undefined;
    const { data, consume } = await grants.consent(cookie, body && get(body, "csrf"));
    const { tid, oid, client_id, redirect_uri, challenge, state, refresh, requested } = data;
    function show(selectionError: boolean) {
      const { presets, groups } = choices(c, scopes, requested);
      const display = {
        tid, client_id, redirect_uri, label: data.label, csrf: data.csrf, selectionError,
        m365: !!c.M365_LISTENER_DIGEST, cloudflare: c.TRUSTED_PROXY_MODE === "cloudflare",
        absoluteGrantTtlS: c.ABSOLUTE_GRANT_TTL_S,
      };
      return consentPage(res, display, presets, groups);
    }
    if (!body) return show(false);
    const binding = { client_id, redirect_uri, challenge, state };
    if (body.get("decision") === "cancel") {
      await consume();
      mark(res, "consent_cancelled");
      return respond(res, rt, txn, binding, new URLSearchParams({ error: "access_denied" }));
    }
    if (body.get("decision") !== "approve") throw new HttpError(400);
    const preset = selection(c, scopes, body, requested);
    if (!preset) {
      if (acceptsHtml(req)) return show(true);
      throw new HttpError(400);
    }
    const selected = resolveSelection(c, scopes, preset)?.scopes;
    if (!selected) throw new HttpError(400);
    await consume();
    mark(res, "consent_approved");
    const approval = { ...binding, tid, oid, preset, scopes: selected };
    try {
      return await finish(res, rt, txn, approval, await entra.refresh(approval, refresh, selected, true));
    } catch (error) {
      if (error instanceof Interaction) return start(res, rt, cookie, binding, approval, error.claims);
      throw error;
    }
  }
  if (route === "POST /token") {
    const body = await form(req);
    if (overflow) {
      const proof = body.get("grant_type") === "authorization_code"
        ? verify(c, "code", body.get("code") ?? "")
        : verify(c, "refresh", body.get("refresh_token") ?? "");
      if (!proof || !rt.reserved.take(source, 120, 3000)) throw new HttpError(429);
    }
    checkResource(body, resource);
    const client = get(body, "client_id");
    const requested = parseScope(body.get("scope"), supported);
    if (body.get("grant_type") === "authorization_code") {
      const pair = await grants.redeem(
        get(body, "code"),
        client,
        get(body, "redirect_uri"),
        get(body, "code_verifier"),
        requested,
      );
      mark(res, "grant_issued");
      return json(res, 200, pair);
    }
    if (body.get("grant_type") === "refresh_token") {
      const pair = await grants.rotate(get(body, "refresh_token"), client, requested);
      mark(res, "grant_refreshed");
      return json(res, 200, pair);
    }
    return json(res, 400, { error: "unsupported_grant_type" });
  }
  if (route === "POST /revoke") {
    const body = await form(req);
    const token = get(body, "token");
    if (overflow && (!(verify(c, "refresh", token) || verify(c, "access", token)) ||
        !rt.reserved.take(source, 120, 3000))) throw new HttpError(429);
    await grants.revoke(token, body.get("client_id") ?? undefined);
    mark(res, "revocation_requested");
    res.end();
    return;
  }
  throw new HttpError(404);
}
