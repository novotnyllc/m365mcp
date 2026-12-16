import { readFileSync } from "node:fs";
import { listenerDigest } from "../src/catalog.ts";
import { client, redirect, setup, verifier } from "./web.ts";

function data(name: string) {
  return readFileSync(new URL("../../infra/" + name, import.meta.url), "utf8");
}
const scopes = JSON.parse(data("m365-scopes.lock.json")).join(" ");
export const pinned = {
  ALLOWED_SCOPES: scopes,
  ENTRA_SCOPES: scopes,
  PERMISSION_GROUPS: data("m365-permissions.json"),
  M365_LISTENER_DIGEST: listenerDigest,
};
export async function compactFixture(extra: Record<string, string> = {}, legacy = false) {
  const app = await setup(
    {
      ...pinned,
      ANALYSIS_PAUSED: "false",
      ...extra,
    },
    legacy,
  );
  const { call, begin } = app;
  async function start() {
    const { cb, cookie, page } = await begin();
    const form = new URLSearchParams({
      csrf: /name="csrf" value="([^"]+)"/.exec(page.body)![1]!,
      decision: "approve",
    });
    for (const [, name] of page.body.matchAll(/name="(access\.[\w-]+)" value="none"/g))
      form.set(name!, "none");
    const approve = () => call(cb.headers.location!, form, { cookie });
    return { page, form, approve };
  }
  async function connect(levels: Record<string, string> = { mail: "read", calendars: "write" }) {
    const { form, approve } = await start();
    for (const [key, value] of Object.entries(levels)) form.set("access." + key, value);
    const response = await approve();
    const code = new URL(response.headers.location!).searchParams.get("code")!;
    const reply = await call(
      "/token",
      new URLSearchParams({
        grant_type: "authorization_code",
        client_id: client,
        redirect_uri: redirect,
        code_verifier: verifier,
        code,
      }),
    );
    return JSON.parse(reply.body) as { access_token: string; refresh_token: string; scope: string };
  }
  function rpc(token: string, method: string, params: object = {}, headers: Record<string, string> = {}) {
    return call("/mcp", JSON.stringify({ method, params, jsonrpc: "2.0", id: 42 }), {
      authorization: "Bearer " + token,
      ...headers,
    });
  }
  return { ...app, start, connect, rpc };
}

// Two independent HTTP dialects intentionally negotiate different metadata.
export function protocol(modern: boolean, name: string) {
  const version = "2026-07-28";
  return modern
    ? {
        headers: { "mcp-protocol-version": version, "mcp-method": "tools/call", "mcp-name": name },
        meta: {
          "io.modelcontextprotocol/protocolVersion": version,
          "io.modelcontextprotocol/clientInfo": { name: "july-client", version: "1" },
          "io.modelcontextprotocol/clientCapabilities": {},
        },
      }
    : { headers: {} as Record<string, string>, meta: {} };
}
