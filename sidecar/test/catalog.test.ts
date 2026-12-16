import { readFileSync } from "node:fs";
import { expect, test, vi } from "vitest";
import { z } from "zod";
import { operationFor, search } from "../src/catalog.ts";
import { parseConfig } from "../src/config.ts";
import { permissionGroups } from "../src/permissions.ts";
import { env } from "./fixtures.ts";

const c = parseConfig(env);
const infra = (name: string) => readFileSync(new URL("../../infra/" + name, import.meta.url), "utf8");
const groups = permissionGroups.parse(JSON.parse(infra("m365-permissions.json"))).groups;
const manifest = JSON.parse(infra("m365-effects.json"));
const names = (all: boolean, write: boolean) =>
  groups
    .filter((g) => all || !g.requiresAll)
    .flatMap((g) => [...(g.read?.tools ?? []), ...(write && g.write ? g.write.tools : [])]);
const full = names(true, true);
test("every pinned operation has the reviewed effect, a typed executor or a withholding reason", () => {
  expect(infra("main.bicep")).toContain("param upstreamDigest string = '" + manifest.image + "'");
  expect(Object.keys(manifest.operations).sort()).toEqual(full.toSorted());
  expect([names(false, false), names(true, false), names(false, true), full].map((n) => n.length)).toEqual([
    185, 191, 367, 379,
  ]);
  const counts = { read: 0, approval: 0, projection: 0 };
  for (const name of full) {
    const entry = manifest.operations[name];
    const op = operationFor(full, name);
    if (!op) {
      expect(manifest.reasons[entry.withheld]).toBeTruthy();
      continue;
    }
    expect(names(true, false).includes(name)).toBe(op.effect === "read");
    expect(op.schema.additionalProperties).toBe(false);
    expect(op.args.safeParse({ confirm: true }).success).toBe(false);
    counts[op.approval ? "approval" : "read"]++;
    if (op.projection) counts.projection++;
    const properties = {};
    let cursor: string | undefined;
    do {
      const page = search(c, "grant", "preset", full, { operation: name, cursor });
      if (!("schema" in page)) throw Error();
      expect(Buffer.byteLength(JSON.stringify(page)) * 2.5).toBeLessThan(12000);
      Object.assign(properties, page.schema.properties);
      cursor = page.nextCursor;
    } while (cursor);
    expect(properties).toEqual(z.toJSONSchema(op.args, { target: "draft-7" }).properties);
  }
  expect(counts).toEqual({ read: 167, approval: 3, projection: 2 });
});
test("filter before ranking, with grant-specific expiring pagination", () => {
  const standard = names(false, false);
  expect(operationFor(standard, "get-subscription")).toBeUndefined();
  expect(operationFor(names(true, false), "get-subscription")).toBeDefined();
  expect(search(c, "pk", "p", standard, { operation: "get-subscription" })).toEqual(
    search(c, "pk", "p", standard, { operation: "unknown" }),
  );
  expect(search(c, "pk", "p", full, { operation: "graph-batch" })).toEqual(
    search(c, "pk", "p", standard, { operation: "unknown" }),
  );
  expect(search(c, "pk", "p", standard, { query: "email" })).toMatchObject({
    items: expect.arrayContaining([expect.objectContaining({ area: "mail" })]),
  });
  const first = search(c, "pk", "p", standard, {});
  if (!first.nextCursor) throw Error();
  const cursor = first.nextCursor;
  expect(search(c, "pk", "p", standard, { cursor })).not.toEqual(first);
  expect(() => search(c, "other", "p", standard, { cursor })).toThrow();
  expect(() => search(c, "pk", "other", standard, { cursor })).toThrow();
  expect(() => search(c, "pk", "p", standard, { cursor, area: "mail" })).toThrow();
  vi.useFakeTimers();
  try {
    vi.advanceTimersByTime(301000);
    expect(() => search(c, "pk", "p", standard, { cursor })).toThrow();
  } finally {
    vi.useRealTimers();
  }
});
test("path and Graph page constraints match the supported operations", () => {
  const valid = (name: string, args: object) => operationFor(full, name)?.args.safeParse(args).success;
  expect(valid("get-sharepoint-site-by-path", { siteId: "contoso.sharepoint.com", path: "teams/hr" })).toBe(
    true,
  );
  expect(
    valid("get-sharepoint-site-by-path", { siteId: "contoso.sharepoint.com", path: "sites/marketing" }),
  ).toBe(true);
  expect(
    valid("get-sharepoint-site-by-path", { siteId: "contoso.sharepoint.com", path: "teams/../hr" }),
  ).toBe(false);
  expect(valid("search-sharepoint-sites", { search: "budget" })).toBe(true);
  expect(valid("list-chats", { top: 51 })).toBe(false);
  expect(valid("list-mail-messages", { select: "attachments" })).toBe(false);
  expect(operationFor(full, "list-online-meetings")).toBeUndefined();
});
test("intent search keeps literal matches and ranks authorized projections", () => {
  for (const [query, name] of [
    ["unread mail", "list-mail-messages"],
    ["upcoming meetings", "get-calendar-view"],
  ] as const) {
    expect(search(c, "pk", "p", full, { query })).toMatchObject({
      items: expect.arrayContaining([expect.objectContaining({ operation: name })]),
    });
  }
});

test("approval strings have an unambiguous visible representation",()=>{
  const schema=operationFor(full,"send-mail")!.args;
  const valid={to:"someone@example.invalid",subject:"مرحبا • São Paulo",text:"מילים\n漢字"};
  expect(schema.parse(valid)).toEqual(valid);
  for(const key of ["subject","text"]) for(const value of ["   ","\t","\u0085","abc\udc00","\ud800def","abc\u2066"])
    expect(schema.safeParse({...valid,[key]:value}).success).toBe(false);
  for(const subject of ["line\u2028break","line\u2029break","\n"])
    expect(schema.safeParse({...valid,subject}).success).toBe(false);
});
