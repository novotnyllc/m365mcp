import type { IncomingMessage, ServerResponse } from "node:http";
import { operationFor, revision } from "../catalog.ts";
import { open, seal } from "../crypto/envelope.ts";
import { equal, random } from "../crypto/pkce.ts";
import { decode, digest, encode } from "../crypto/tokens.ts";
import { dispatchApproved, type Direct } from "../dispatch.ts";
import { resolveSelection } from "../permissions.ts";
import { Actions, type Outcome, type Reference } from "../store/actions.ts";
import { Denied, now, type Metadata } from "../store/types.ts";
import { outcomePage, reviewPage, startPage } from "./action-page.ts";
import { form, get, HttpError } from "./request.ts";
import type { Runtime } from "./server.ts";

interface BrowserState extends Reference {
  cookieHash: string;
}
interface Callback extends BrowserState {
  started: number;
  verifier: string;
  nonce: string;
}
interface Proof {
  access?: string;
  expires: number;
  csrf: string;
}

export function installActions(rt: Runtime) {
  if (rt.c.M365_LISTENER_DIGEST) rt.services.actions = new Actions(rt.c, rt.grants.db);
}

const scopes = new Map([
  ["send-mail", "Mail.Send"],
  ["create-calendar", "Calendars.ReadWrite"],
  ["create-todo-task-list", "Tasks.ReadWrite"],
]);
function scopeFor(rt: Runtime, grant: Metadata, input: Direct, reconcile: boolean) {
  const selection = resolveSelection(rt.c, rt.scopes, grant.preset);
  const operation = operationFor(selection?.tools ?? [], input.operation);
  const required = scopes.get(input.operation);
  if (!grant.preset.startsWith("p2.") || !required || !operation?.approval ||
      !operation.args.safeParse(input.arguments).success || input.revision !== revision ||
      !grant.scopes.includes(required) || !selection?.scopes.includes(required)) throw new Denied();
  return reconcile ? null : required;
}

function setCookie(res: ServerResponse, ref: Reference, value: string) {
  const ttl = value ? Math.max(0, ref.expires - now()) : 0;
  res.appendHeader("Set-Cookie", `__Host-action-${ref.version}=${value}; Path=/; Max-Age=${ttl}; Secure; HttpOnly; SameSite=Lax`);
}

function cookie(req: IncomingMessage, ref: Reference) {
  const name = "__Host-action-" + ref.version + "=";
  const list = req.headers.cookie?.split(/;\s*/).filter(c => c.startsWith(name));
  if (!list?.length) return;
  if (list.length !== 1) throw new Denied();
  const value = list[0]!.slice(name.length);
  if (!/^[\w-]{43}$/.test(value)) throw new Denied();
  return value;
}
function verifyCookie(req: IncomingMessage, state: BrowserState) {
  const value = cookie(req, state);
  if (!value || !equal(digest(value), state.cookieHash)) throw new Denied();
  return Buffer.from(value, "base64url");
}

function redirect(res: ServerResponse, url: URL) {
  res.writeHead(303, { Location: url.href });
  res.end();
}

async function action(
  req: IncomingMessage, res: ServerResponse, path: string, query: URLSearchParams, rt: Runtime, store: Actions,
) {
  const c = rt.c;
  if (req.headers.host !== new URL(c.PUBLIC_BASE_URL).host || (path !== "/callback" && query.size))
    throw new Denied();

  // Link previews cannot authorize, change state, consume a ticket or see its contents.
  const link = /^\/actions\/([\w-]{100,2048})$/.exec(path)?.[1];
  if (link && req.method === "GET") {
    const ref = decode<Reference>(c, "action-link", link);
    if (ref.expires <= now()) return outcomePage(res, "expired");
    const existing = cookie(req, ref);
    const secret = existing ?? random();
    if (!existing) setCookie(res, ref, secret);
    return startPage(res, encode(c, "action-start", { ...ref, cookieHash: digest(secret) }, 86400));
  }

  if (path === "/callback" && req.method === "GET") {
    const state = get(query, "state");
    const ref = decode<Callback>(c, "action-state", state.slice("action.".length));
    verifyCookie(req, ref);
    if (ref.expires <= now()) return outcomePage(res, "expired");
    const pending = await store.review(ref);
    if (!pending.payload || pending.payload.callback !== digest(state)) throw new Denied();
    // Consume before contacting Entra. Even a rejected or interrupted exchange
    // cannot be replayed. A new sign-in creates a different challenge.
    const consumed = random();
    await pending.update({ callback: consumed });
    if (query.has("error")) {
      if (query.has("code") || query.get("error") !== "access_denied") throw new Denied();
      return outcomePage(res, "invalid", 403);
    }
    const { grant, input } = pending.payload;
    const scope = scopeFor(rt, grant, input, pending.reconcile);
    const fresh = await rt.entra.exchangeAction(
      get(query, "code"), ref.verifier, ref.nonce, query.get("iss"), scope, ref.started,
    );
    if (fresh.tid !== grant.tid || fresh.oid !== grant.oid) throw new Denied();
    const token = scope && "access" in fresh ? fresh : undefined;
    if (scope && (!token?.access || token.expires <= now())) throw new Denied();
    await rt.grants.confirmGrant(grant);
    const current = await store.review(ref);
    if (!current.payload || current.payload.callback !== consumed) throw new Denied();
    const secret = random();
    const { pk, id, version, expires } = ref;
    // Only forms issued after the signed authentication-time check can act.
    const csrf = encode(c, "action-review-v2", { pk, id, version, expires, cookieHash: digest(secret) }, 86400);
    // This token never reaches the browser and is unreadable with storage and
    // master keys alone. The signed-in browser holds the other key until POST.
    const proof = seal(c, "action-token", Buffer.from(secret, "base64url"), {
      access: token?.access, expires: token?.expires ?? expires, csrf: digest(csrf),
    });
    await current.update({ proof });
    await rt.grants.confirmGrant(grant);
    if (ref.expires <= now()) return outcomePage(res, "expired");
    setCookie(res, ref, secret);
    return reviewPage(res, grant, fresh.label, input, expires, csrf, current.reconcile);
  }

  if (req.method !== "POST" || !["/actions/start", "/actions/decision"].includes(path)) throw new HttpError(404);
  if (req.headersDistinct.origin?.length !== 1 || req.headers.origin !== c.PUBLIC_BASE_URL) throw new Denied();
  const body = await form(req);
  const start = path === "/actions/start";
  const csrf = get(body, "csrf");
  const ref = decode<BrowserState>(c, start ? "action-start" : "action-review-v2", csrf);
  if (ref.expires <= now()) return outcomePage(res, "expired");
  const secret = verifyCookie(req, ref);
  const pending = await store.review(ref);
  if (!pending.payload) {
    if (start) throw new Denied();
    if (pending.duplicate) return outcomePage(res, "duplicate");
    return outcomePage(res, pending.reconcile && pending.status === "declined" ? "blocked" : pending.status);
  }
  const { grant, input, proof } = pending.payload;
  const scope = scopeFor(rt, grant, input, pending.reconcile);
  if (start) {
    if (body.size !== 1) throw new Denied();
    await rt.grants.confirmGrant(grant);
    const { url, verifier, nonce } = rt.entra.authorizeAction(scope);
    const state = "action." + encode(c, "action-state", { ...ref, verifier, nonce, started: now() }, 300);
    await pending.update({ callback: digest(state) });
    url.searchParams.set("state", state);
    return redirect(res, url);
  }
  const decision = get(body, "decision");
  if (!proof || (decision !== "approve" && decision !== "decline" && decision !== "reconcile") ||
      (decision === "reconcile" && (body.size !== 3 || body.get("checked") !== "yes")) ||
      (decision === "approve" && body.size !== 2) ||
      (decision === "decline" && body.size !== 2 && !(body.size === 3 && body.get("checked") === "yes")))
    throw new Denied();
  const credential = open<Proof>(c, "action-token", secret, proof);
  if (credential.expires <= now() || !equal(credential.csrf, digest(csrf))) throw new Denied();
  setCookie(res, ref, "");
  const confirm = () => rt.grants.confirmGrant(grant);
  const revalidate = async (signal?: AbortSignal) => {
    await confirm();
    signal?.throwIfAborted();
    if (res.destroyed || credential.expires <= now()) throw new Denied();
  };
  if (decision === "decline") {
    await pending.decide(decision, revalidate);
    return outcomePage(res, pending.reconcile ? "blocked" : "declined");
  }
  const count = rt.pending.get(grant.pk) ?? 0;
  if (count >= 4 || !rt.sessions.take(grant.pk, 60, 6000)) throw new HttpError(429);
  rt.pending.set(grant.pk, count + 1);
  const controller = new AbortController();
  res.once("close", () => controller.abort());
  try {
    const remaining = Math.min(ref.expires, credential.expires) * 1000 - Date.now();
    if (remaining <= 0 || res.destroyed) throw new Denied();
    const signal = AbortSignal.any([controller.signal, AbortSignal.timeout(Math.min(remaining, 15000))]);
    if (decision === "reconcile") {
      await revalidate(signal);
      await pending.decide(decision, () => revalidate(signal));
      return outcomePage(res, "reconciled");
    }
    if (pending.reconcile || !credential.access) throw new Denied();
    try {
      await pending.decide("approve", () => revalidate(signal));
    } catch (error) {
      // A competing confirmation won. Display the suppression without
      // dispatching or adopting the other browser's proof.
      if (error instanceof Denied && (await store.review(ref)).duplicate)
        return outcomePage(res, "duplicate");
      throw error;
    }
    let status: Exclude<Outcome, "pending"> = "completed";
    try {
      // dispatchApproved repeats the authoritative grant and policy checks
      // after the claim. Never retry the mutation, including on transport loss.
      await dispatchApproved(rt, grant, credential.access, input, signal);
    } catch (error) {
      status = error instanceof Denied || error instanceof HttpError && [400, 429].includes(error.status)
        ? "failed" : "unknown";
    }
    try {
      await store.finish(ref, status, confirm);
      await confirm();
    } catch {
      return outcomePage(res, "unknown");
    }
    return outcomePage(res, status);
  } finally {
    const left = (rt.pending.get(grant.pk) ?? 1) - 1;
    if (left) rt.pending.set(grant.pk, left);
    else rt.pending.delete(grant.pk);
  }
}

export async function actionRoute(req: IncomingMessage, res: ServerResponse, path: string, query: URLSearchParams, rt: Runtime) {
  if (!(rt.services.actions instanceof Actions)) throw new HttpError(404);
  try {
    await action(req, res, path, query, rt, rt.services.actions);
  } catch (error) {
    if (res.headersSent || error instanceof HttpError) throw error;
    return outcomePage(res, "invalid", error instanceof Denied ? 403 : 503);
  }
}
