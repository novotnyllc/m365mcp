import { expect, test } from "vitest";
import http from "node:http";
import { listen, setup } from "./web.ts";
import { discover } from "../src/http/server.ts";

test("custom API scope, single-origin tool enforcement and readiness", async () => {
  const origin = await listen(http.createServer((_req, res) => res.end("{}")));
  const scope = "api://custom/access_as_user";
  const { call, login } = await setup({
    ALLOWED_SCOPES: scope,
    ENTRA_SCOPES: scope,
    PRESETS: JSON.stringify([{ name: "Custom", origin, tools: ["safe"] }]),
  });
  expect((await call("/readyz")).status).toBe(200);
  const pair = await login("Custom");
  expect(pair.scope).toBe(scope);
  const invoke = (name: string) =>
    call("/mcp", JSON.stringify({ jsonrpc: "2.0", id: 1, method: "tools/call", params: { name } }), {
      Authorization: "Bearer " + pair.access_token,
    });
  expect((await invoke("safe")).status).toBe(200);
  expect((await invoke("write")).status).toBe(403);
});
test("discovery outside the locked union fails", async () => {
  const { c } = await setup();
  await expect(discover({ ...c, ALLOWED_SCOPES: ["read"] })).rejects.toThrow();
});

test("operator can inspect grant metadata and revoke without unwrapping credentials", async () => {
  const { manage } = await import("../src/cli.ts");
  const { tid, oid } = await import("./fixtures.ts");
  const { login, db, rt } = await setup();
  const pair = await login();
  const args = ["--tid", tid, "--oid", oid];
  const rows = await manage(["list-grants", ...args], db);
  expect(rows).toMatchObject([
    {
      client_id: "https://client.example.org/app",
      preset: "Read-Only",
      scopes: ["read"],
      created_at: expect.any(Number),
      last_used_at: expect.any(Number),
    },
  ]);
  expect(JSON.stringify(rows)).not.toMatch(/delegated|private|box|token/);
  expect(await manage(["revoke-grants", ...args], db)).toEqual({ revoked: 1 });
  await expect(rt.grants.session(pair.access_token)).rejects.toThrow();
});
