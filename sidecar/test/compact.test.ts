import { expect, test, vi } from "vitest";
import { compactFixture, pinned } from "./compact-fixture.ts";
import { parseConfig } from "../src/config.ts";
import { env } from "./fixtures.ts";
import { client, setup } from "./web.ts";
import { listenerDigest } from "../src/catalog.ts";
import { legacyUntil, resolveSelection } from "../src/permissions.ts";
import { tools } from "../src/http/compact.ts";

const july = "2026-07-28";
const clientInfo = { name: "compact", version: "1" };
const _meta = {
  "io.modelcontextprotocol/protocolVersion": july,
  "io.modelcontextprotocol/clientCapabilities": {},
  "io.modelcontextprotocol/clientInfo": clientInfo,
};
const headers = (method: string) => ({ "mcp-protocol-version": july, "mcp-method": method });
test("July discovery works before initialization, list is small and private in both dialects", async () => {
  const { connect, rpc, incoming, rt, call } = await compactFixture();
  const pair = await connect();
  const token = pair.access_token;
  expect((await rt.grants.session(token)).preset.startsWith("p2.")).toBe(true);
  const discovery = await rpc(token, "server/discover", { _meta }, headers("server/discover"));
  expect(JSON.parse(discovery.body).result).toMatchObject({
    resultType: "complete",
    cacheScope: "private",
    ttlMs: 0,
  });
  const hello = await rpc(token, "initialize", {
    clientInfo,
    capabilities: {},
    protocolVersion: "2025-11-25",
  });
  expect(JSON.parse(hello.body).result.protocolVersion).toBe("2025-11-25");
  for (const current of [true, false]) {
    const list = await rpc(
      token,
      "tools/list",
      current ? { _meta } : {},
      current ? headers("tools/list") : {},
    );
    expect(list.headers["cache-control"]).toBe("no-store");
    expect(JSON.parse(list.body).result.tools).toEqual(tools);
    expect(tools.map((t) => t.name)).toEqual(["discover", "read", "write", "analyze"]);
    expect(Buffer.byteLength(list.body)).toBeLessThan(5000);
    expect(list.body).not.toContain("send-mail");
  }
  const result = await rpc(
    token,
    "tools/call",
    { name: "discover", arguments: { area: "mail" }, _meta },
    { ...headers("tools/call"), "mcp-name": "discover" },
  );
  expect(JSON.parse(result.body).result.structuredContent.items.length).toBeGreaterThan(0);
  expect(Buffer.byteLength(result.body)).toBeLessThanOrEqual(4096);
  expect((await rpc(token, "tools/list", { _meta })).status).toBe(400);
  expect((await rpc(token, "tools/list", {}, headers("tools/list"))).status).toBe(400);
  expect((await rpc(token, "tools/list", { _meta }, headers("tools/call"))).status).toBe(400);
  expect((await rpc(token, "tools/list", {}, { origin: "https://other.invalid" })).status).toBe(403);
  expect((await rpc(token, "resources/list")).status).toBe(404);
  expect(
    JSON.parse((await rpc(token, "tools/call", { name: "list-mail-messages", arguments: {} })).body).error,
  ).toBeTruthy();
  expect(
    (
      await call("/mcp", '{"jsonrpc":"2.0","id":1,"method":"tools/list","m\\u0065thod":"tools/list"}', {
        authorization: "Bearer " + token,
      })
    ).status,
  ).toBe(400);
  const refresh = await rt.grants.rotate(pair.refresh_token, client);
  expect(refresh.scope).toBe(pair.scope);
  expect((await rt.grants.session(refresh.access_token)).preset.startsWith("p2.")).toBe(true);
  expect(incoming).toHaveLength(0);
});
test("no code mode selector or unsupported tier can be submitted", async () => {
  const { start } = await compactFixture();
  const { page, form, approve } = await start();
  expect(page.body).toContain("entire program");
  expect(page.body).not.toContain("access.shared-send");
  form.set("access.mail", "write");
  expect((await approve()).status).toBe(400);
  form.set("access.mail", "read");
  for (const name of ["preset", "analysis", "codeMode"]) {
    form.set(name, "yes");
    expect((await approve()).status).toBe(400);
    form.delete(name);
  }
  expect((await approve()).status).toBe(302);
});
test("rollbacks reject compact tokens and legacy refresh cannot slide the migration deadline", async () => {
  vi.spyOn(Date, "now").mockReturnValue((legacyUntil - 86400) * 1000);
  const app = await compactFixture({}, true);
  const old = await app.connect({ mail: "read" });
  app.c.M365_LISTENER_DIGEST = listenerDigest;
  const refreshed = await app.rt.grants.rotate(old.refresh_token, client);
  const session = await app.rt.grants.session(refreshed.access_token);
  expect(session.absolute_expiry).toBe(legacyUntil);
  expect(session.preset.startsWith("p1.")).toBe(true);
  const current = await app.connect();
  const compact = await app.rt.grants.session(current.access_token);
  expect(
    resolveSelection({ ...app.c, M365_LISTENER_DIGEST: undefined }, app.rt.scopes, compact.preset),
  ).toBeUndefined();
  const time = vi.spyOn(Date, "now").mockReturnValue(legacyUntil * 1000);
  expect(resolveSelection(app.c, app.rt.scopes, session.preset)).toBeUndefined();
  time.mockRestore();
});
test.each(["none", "aca", "cloudflare"])(
  "the M365 profile is independent of proxy %s",
  (TRUSTED_PROXY_MODE) => {
    const groups = JSON.parse(pinned.PERMISSION_GROUPS);
    groups.groups[0].label = "Custom policy";
    const custom = { ...env, ...pinned, TRUSTED_PROXY_MODE, PERMISSION_GROUPS: JSON.stringify(groups) };
    expect(() => parseConfig(custom)).toThrow();
    expect(() => parseConfig({ ...env, TRUSTED_PROXY_MODE, ANALYSIS_CONTROLLER_URL: "https://controller" })).toThrow();
    expect(parseConfig({ ...custom, M365_LISTENER_DIGEST: undefined }).M365_LISTENER_DIGEST).toBeUndefined();
    expect(parseConfig({ ...env, ...pinned, TRUSTED_PROXY_MODE }).M365_LISTENER_DIGEST).toBe(listenerDigest);
    for (const pin of ["a".repeat(64), undefined])
      expect(() =>
        parseConfig({ ...env, ...pinned, TRUSTED_PROXY_MODE, M365_LISTENER_DIGEST: pin }),
      ).toThrow();
  },
);

test("production startup requires a working service configuration and limits disclosures to pinned grants", async () => {
  const { installServices } = await import("../src/services.ts");
  const app = await compactFixture();
  expect(() => installServices(app.rt, {})).toThrow();
  expect(app.rt.services).toEqual({});
  const { page } = await app.start();
  expect(page.body).toContain("Subscription IDs and expiration times");
  expect(page.body).not.toContain("Search, downloads and batch requests");
  expect(page.body).not.toContain("Across all areas");
  expect(page.body.match(/Page contents are excluded/g)).toHaveLength(2);
  expect(page.body).toContain("including any earlier results");
  expect(page.body).toContain("without asking again");
  const generic = await compactFixture({}, true);
  installServices(generic.rt, {});
  expect(generic.rt.services).toEqual({});
});

test.each(["GET", "DELETE"])("unsupported M365 stream method %s advertises POST without touching grants", async method => {
  const { connect, call, db, incoming } = await compactFixture();
  const { access_token } = await connect();
  const before = db.calls;
  for (const authorization of ["Bearer " + access_token, "Bearer invalid", ""]) {
    const response = await call("/mcp", undefined, { authorization, accept: "text/event-stream" }, method);
    expect(response.status).toBe(405);
    expect(response.headers).toMatchObject({ allow: "POST", "cache-control": "no-store" });
    expect(response.headers["www-authenticate"]).toBeUndefined();
    expect(response.headers["mcp-session-id"]).toBeUndefined();
    expect(response.body).toBe("");
  }
  expect((await call("/mcp", undefined, { origin: "https://other.invalid" }, method)).status).toBe(403);
  expect((await call("/mcp", "{}")).status).toBe(401);
  expect(db.calls).toBe(before);
  expect(incoming).toHaveLength(0);
  const generic = await setup();
  expect((await generic.call("/mcp", undefined, {}, method)).status).toBe(404);
});

test("omitted and empty discovery arguments agree and retired tools cannot execute", async () => {
  const { connect, rpc, incoming } = await compactFixture({ ANALYSIS_PAUSED: "true" });
  const { access_token } = await connect({ mail: "read" });
  const call = async (params: object) => JSON.parse((await rpc(access_token, "tools/call", params)).body);
  const overview = (await call({ name: "discover" })).result;
  expect(overview).toEqual((await call({ name: "discover", arguments: {} })).result);
  expect(overview.structuredContent).toMatchObject({ families: [{ family: "mail", writes: 0 }], analysis: "paused" });
  expect(JSON.parse(overview.content[0].text)).toEqual(overview.structuredContent);
  for (const name of ["search", "execute"]) expect((await call({ name, arguments: {} })).error).toBeTruthy();
  expect(incoming).toHaveLength(0);
});

test("July metadata permits absent client info, with mandatory capabilities", async () => {
  const { connect, rpc } = await compactFixture();
  const { access_token } = await connect();
  const request = (meta: object) => rpc(access_token, "tools/list", { _meta: meta }, headers("tools/list"));
  const minimal = { ..._meta, "io.modelcontextprotocol/clientInfo": undefined };
  expect((await request(minimal)).status).toBe(200);
  expect((await request({ ...minimal, "io.modelcontextprotocol/clientInfo": null })).status).toBe(400);
  expect((await request({ ...minimal, "io.modelcontextprotocol/clientCapabilities": undefined })).status).toBe(400);
});

test("legacy write grants cannot bypass durable request claims through named tools", async () => {
  const app = await compactFixture({}, true);
  const old = await app.connect({ send: "write" });
  const cached = await app.rt.grants.session(old.access_token);
  expect(cached.preset.startsWith("p1.")).toBe(true);
  app.c.M365_LISTENER_DIGEST = listenerDigest;
  expect(resolveSelection(app.c, app.rt.scopes, cached.preset)).toBeUndefined();
  expect((await app.rpc(old.access_token, "tools/call", { name: "send-mail", arguments: {} })).status).toBe(401);
  await expect(app.rt.grants.rotate(old.refresh_token, client)).rejects.toThrow();
  expect(app.incoming).toHaveLength(0);
});

test("refresh cannot renew a legacy read grant past its earlier idle expiry", async () => {
  const expiry = legacyUntil - 86400;
  const clock = vi.spyOn(Date, "now").mockReturnValue((expiry - 90 * 86400) * 1000);
  const app = await compactFixture({}, true);
  const old = await app.connect({ mail: "read" });
  app.c.M365_LISTENER_DIGEST = listenerDigest;
  clock.mockReturnValue((expiry - 120) * 1000);
  app.refresh.mockResolvedValue({ access: "delegated", refresh: "rotated", expires: expiry + 3600 });
  const pair = await app.rt.grants.rotate(old.refresh_token, client);
  expect(pair.expires_in).toBe(120);
  expect(await app.rt.grants.session(pair.access_token)).toMatchObject({ idle_expiry: expiry, absolute_expiry: expiry });
  clock.mockReturnValue(expiry * 1000);
  await expect(app.rt.grants.rotate(pair.refresh_token, client)).rejects.toThrow();
  await expect(app.rt.grants.session(pair.access_token)).rejects.toThrow();
});
