import { expect, test } from "vitest";
import { parseConfig } from "../src/config.ts";
import { env, tid, oid } from "./fixtures.ts";

test.each([
  undefined,
  "",
  "  ",
  "example.org,",
  "example.org,,a.org",
  "me",
  "common",
  "organizations",
  "consumers",
  "*.org",
  "test.org?a",
  "test.org/b",
  "evil..org",
  "127.0.0.1",
  "-bad.org",
  "9188040d-6c67-4c5b-b112-36a304b66dad",
  "F8CDEF31-A31E-4B4A-93E4-5F571E91255A",
])("reject invalid tenant list %s", (ALLOWED_TENANTS) => {
  expect(() => parseConfig({ ...env, ALLOWED_TENANTS })).toThrow();
});

test.each([
  { ALLOWED_SUBJECTS: "bad@example.org" },
  { ALLOWED_SUBJECTS: "common/" + oid },
  { ALLOWED_SUBJECTS: tid + "/test@example.org" },
  { ALLOWED_SCOPES: "" },
  { ENTRA_SCOPES: "write" },
  { ALLOWED_HOSTS: "mcp.example.com,*.example.com" },
  { ALLOWED_HOSTS: "other.example.com" },
  { PUBLIC_BASE_URL: "https://mcp.example.com/callback" },
  { PUBLIC_BASE_URL: "http://mcp.example.com" },
  { ALLOWED_CIMD_CLIENTS: "https://ok.test@evil.test/client" },
  { ALLOW_DCR: "yes" },
  { MASTER_KEYS: "{" },
  { MASTER_KEYS: "{}" },
  { MASTER_KEYS: JSON.stringify({ x: Buffer.alloc(31).toString("base64") }) },
  { PRESETS: '[{"name":"x","origin":"http://remote.test"}]' },
  { PRESETS: '[{"name":"x","origin":"https://a.test","tool":["list"]}]' },
  { PASSTHROUGH: '[{"path":"/mcp","origins":["http://127.0.0.1:3000"]}]' },
  { PASSTHROUGH: '[{"path":"/files","origins":["http://127.0.0.1:3000"]}]' },
  { ABSOLUTE_GRANT_TTL_S: "-100" },
])("reject unsafe settings %#", (overrides) => {
  expect(() => parseConfig({ ...env, ...overrides })).toThrow();
});

test("secure defaults, narrowest preset first and optional subject-only policy", () => {
  const config = parseConfig(env);
  expect(config.ALLOWED_TENANTS).toEqual(["example.org", "partner.test"]);
  expect(config.PRESETS[0]?.name).toBe("Read-Only");
  expect(config.ALLOW_DCR).toBe(false);
  expect(config.PRIVATE_REDIRECT_SCHEMES).toEqual([]);
  expect(config.PASSTHROUGH).toEqual([]);
  expect(config.ABSOLUTE_GRANT_TTL_S).toBeUndefined();
  const subjects = ["example.org/" + oid, tid + "/" + oid];
  expect(
    parseConfig({ ...env, ALLOWED_TENANTS: undefined, ALLOWED_SUBJECTS: subjects.join(",") }).ALLOWED_SUBJECTS,
  ).toEqual(subjects);
});

test("master rotation, generic tool policy, CIMD restrictions and ceiling", () => {
  const config = parseConfig({
    ...env,
    MASTER_KEYS: JSON.stringify({ ...JSON.parse(env.MASTER_KEYS), old: Buffer.alloc(32, 2).toString("base64") }),
    ACTIVE_KID: "current",
    PRESETS: JSON.stringify([{ name: "Custom", origin: "https://tools.example.com", tools: ["list"] }]),
    ALLOWED_CIMD_CLIENTS: "https://example.com/apps/,https://example.com/client.json",
    ABSOLUTE_GRANT_TTL_S: "300",
  });
  expect(config.PRESETS[0]?.tools).toEqual(["list"]);
  expect(config.MASTER_KEYS.get("old")).toEqual(Buffer.alloc(32, 2));
  expect(config.ALLOWED_CIMD_CLIENTS).toHaveLength(2);
  expect(config.ABSOLUTE_GRANT_TTL_S).toBe(300);
});
test("only Cosmos accepts Azure's explicit default port, normalizing the SDK origin", async () => {
  const { cosmosConfig } = await import("../src/config.ts");
  const origin = "https://db.documents.azure.com";
  for (const suffix of [":443", ":443/", "/"]) {
    const settings = { ...env, COSMOS_ENDPOINT: origin + suffix };
    expect(cosmosConfig.parse(settings).COSMOS_ENDPOINT).toBe(origin);
    expect(parseConfig(settings).COSMOS_ENDPOINT).toBe(origin);
  }
  for (const invalid of [
    origin + "/:443",
    origin + ":443/path",
    origin + ":443?a=1",
    origin + ":443/#",
    "https://user@db.documents.azure.com:443/",
  ]) {
    expect(() => parseConfig({ ...env, COSMOS_ENDPOINT: invalid })).toThrow();
  }
  expect(() => parseConfig({ ...env, PUBLIC_BASE_URL: env.PUBLIC_BASE_URL + ":443" })).toThrow();
});
