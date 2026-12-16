import { readFileSync } from "node:fs";
import { expect, test, vi } from "vitest";
import { z } from "zod";
import { operationFor, search, revision } from "../src/catalog.ts";
import { parseConfig } from "../src/config.ts";
import { choices, permissionGroups, policyVersion, resolveSelection, selection } from "../src/permissions.ts";
import { digest } from "../src/crypto/tokens.ts";
import { directResult } from "../src/direct-results.ts";
import { pinned } from "./compact-fixture.ts";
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
  const counts = { read: 0, write: 0, projection: 0 };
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
    counts[op.effect === "read" ? "read" : "write"]++;
    if (op.projection) counts.projection++;
    const page = search(c, "grant", "preset", full, { operation: name });
    if (!("schema" in page)) throw Error();
    expect(Buffer.byteLength(JSON.stringify(page)) * 2.5).toBeLessThan(12000);
    expect(page.schema).toEqual(z.toJSONSchema(op.args, { target: "draft-7" }));
    expect(page.tool).toBe(op.effect === "read" ? "read" : "write");
    for (const input of page.inputs) {
      if (input.operation) expect(operationFor(full, input.operation)?.effect).toBe("read");
    }
  }
  expect(counts).toEqual({ read: 167, write: 3, projection: 2 });
});
test("filter before ranking, with grant-specific expiring pagination", () => {
  const standard = names(false, false);
  expect(operationFor(standard, "get-subscription")).toBeUndefined();
  expect(operationFor(names(true, false), "get-subscription")).toBeDefined();
  expect(search(c, "pk", "p", standard, { operation: "get-subscription" })).toEqual(
    search(c, "pk", "p", standard, { operation: "unknown" }),
  );
  expect(search(c, "pk", "p", standard, { operation: "graph-batch" })).toEqual(
    search(c, "pk", "p", standard, { operation: "unknown" }),
  );
  expect(search(c, "pk", "p", standard, { query: "email" })).toMatchObject({
    items: expect.arrayContaining([expect.objectContaining({ area: "mail" })]),
  });
  const first = search(c, "pk", "p", standard, { area: "mail" });
  if (!("nextCursor" in first) || !first.nextCursor) throw Error();
  const cursor = first.nextCursor;
  expect(search(c, "pk", "p", standard, { cursor, area: "mail" })).not.toEqual(first);
  expect(() => search(c, "other", "p", standard, { cursor, area: "mail" })).toThrow();
  expect(() => search(c, "pk", "other", standard, { cursor, area: "mail" })).toThrow();
  expect(() => search(c, "pk", "p", standard, { cursor, area: "teams" })).toThrow();
  vi.useFakeTimers();
  try {
    vi.advanceTimersByTime(301000);
    expect(() => search(c, "pk", "p", standard, { cursor, area: "mail" })).toThrow();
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

test("message strings have an unambiguous visible representation",()=>{
  const schema=operationFor(full,"send-mail")!.args;
  const valid={to:"someone@example.invalid",subject:"مرحبا • São Paulo",text:"מילים\n漢字"};
  expect(schema.parse(valid)).toEqual(valid);
  for(const key of ["subject","text"]) for(const value of ["   ","\t","\u0085","abc\udc00","\ud800def","abc\u2066"])
    expect(schema.safeParse({...valid,[key]:value}).success).toBe(false);
  for(const subject of ["line\u2028break","line\u2029break","\n"])
    expect(schema.safeParse({...valid,subject}).success).toBe(false);
});

test("direct grants reject the previous compact policy and gate channel files by scope", () => {
  const config = parseConfig({ ...env, ...pinned });
  const listeners = new Map<string, string[]>();
  const grant = (...selected: string[]) => {
    const form = new URLSearchParams({ csrf: "test", decision: "allow" });
    for (const group of choices(config, listeners).groups!) form.set("access." + group.id, selected.includes(group.id) ? "read" : "none");
    return selection(config, listeners, form)!;
  };
  const prior = policyVersion({ ...config, M365_LISTENER_DIGEST: undefined }, listeners);
  const old = "p2." + digest(JSON.stringify([prior, "v1.z1hfm0dBX2fAuZgdEf-hjw"]));
  const current = grant("teams");
  expect(current.startsWith("p2.")).toBe(true);
  expect(resolveSelection(config, listeners, old + current.slice(old.length))).toBeUndefined();
  const tools = (...selected: string[]) => resolveSelection(config, listeners, grant(...selected))!.tools!;
  const folder = "get-channel-files-folder";
  const teams = tools("teams");
  expect(operationFor(teams, folder)).toBeUndefined();
  expect(search(config, "pk", current, teams, { operation: folder }))
    .toEqual(search(config, "pk", current, teams, { operation: "unknown" }));
  for (const area of ["files", "sites", "groups"]) {
    expect(operationFor(tools("teams", area), folder)?.operation).toBe(folder);
    expect(operationFor(tools(area), folder)).toBeUndefined();
  }
  expect(tools("tasks")).not.toContain("list-planner-tasks");
  expect(tools("planner")).not.toContain("list-todo-tasks");
});

test("overview, browse and misses show only the granted workload", () => {
  const mail = groups.find((g) => g.id === "mail")!.read!.tools;
  const paused = { ...c, ANALYSIS_PAUSED: true };
  const find = (input: object) => search(paused, "pk", "p", mail, input);
  expect(find({})).toMatchObject({ families: [{ family: "mail", reads: 7, writes: 0 }], analysis: "paused" });
  expect(find({ family: "mail" })).toMatchObject({ areas: [{ area: "mail", count: 7 }] });
  expect(find({ family: "teams" })).toEqual(find({ query: "unknown" }));
  expect(find({ operation: "list-mail-messages" })).toMatchObject({ analysis: { status: "paused" } });
  expect(find({ operation: "list-mail-folder-messages" })).toMatchObject({
    inputs: [{ argument: "mailFolderId", operation: "list-mail-folders", field: "value[].id" }],
  });
  expect(() => find({ family: "mail", operation: "get-mail-message" })).toThrow();
});

test("browse covers each executable operation once and fits framed results", () => {
  const browse = (input: object) => {
    const page = search(c, "pk", "p", full, input);
    const json = JSON.stringify(page);
    expect(Buffer.byteLength(json) + Buffer.byteLength(JSON.stringify(json))).toBeLessThanOrEqual(3100);
    return page;
  };
  const overview = browse({});
  if (!("families" in overview)) throw Error();
  expect(overview.families).toHaveLength(9);
  const found: string[] = [];
  for (const { family } of overview.families) {
    const group = browse({ family });
    if (!("areas" in group) || !group.areas) throw Error();
    for (const { area } of group.areas) {
      let cursor: string | undefined;
      do {
        const page = browse({ area, cursor });
        if (!("items" in page)) throw Error();
        found.push(...page.items.map((item) => item.operation));
        cursor = "nextCursor" in page ? page.nextCursor : undefined;
      } while (cursor);
    }
  }
  expect(found.sort()).toEqual(full.filter((name) => operationFor(full, name)).sort());
});

test("natural requests rank the correct resource and unsupported writes do not suggest containers", () => {
  for (const [query, operation] of [
    ["show me my unread emails", "list-mail-messages"], ["what's on my calendar tomorrow", "get-calendar-view"],
    ["files in a Teams channel", "get-channel-files-folder"], ["todo", "list-todo-task-lists"],
    ["calendar", "get-calendar-view"], ["send a message", "send-mail"],
  ]) {
    const page = search(c, "pk", "p", full, { query });
    if (!("items" in page)) throw Error();
    expect(page.items[0]?.operation).toBe(operation);
  }
  for (const query of ["create meeting", "create task", "create a task in my To Do list", "create a task on my list"])
    expect(search(c, "pk", "p", full, { query })).toMatchObject({ items: [] });
  expect(search(c, "pk", "p", full, { query: "create a To Do list" })).toMatchObject({
    items: [expect.objectContaining({ operation: "create-todo-task-list" })],
  });
  expect(search(c, "pk", "p", full, { query: "send-mail" })).toMatchObject({
    revision, items: [expect.objectContaining({ operation: "send-mail", schema: expect.any(Object) })],
  });
});

test("channel folder to workbook chain accepts projected IDs without relaxing other identifiers", () => {
  expect(search(c, "pk", "p", full, { operation: "get-channel-files-folder" })).toMatchObject({
    outputs: [
      { field: "parentReference.driveId", argument: "driveId", operation: "list-folder-files" },
      { field: "id", argument: "driveItemId", operation: "list-folder-files" },
    ],
  });
  expect(search(c, "pk", "p", ["get-channel-files-folder"], { operation: "get-channel-files-folder" }))
    .toMatchObject({ outputs: [] });
  const folder = directResult("get-channel-files-folder", { id: "folder", parentReference: { driveId: "drive" } });
  const driveId = z.object({ driveId: z.string() }).parse(folder.parentReference).driveId;
  const args = { driveId, driveItemId: folder.id };
  expect(operationFor(full, "list-folder-files")!.args.parse(args)).toEqual(args);
  const children = directResult("list-folder-files", { value: [{ id: "workbook", name: "test.xlsx" }] });
  const rows = z.array(z.object({ id: z.string() }));
  const book = { driveId, driveItemId: rows.parse(children.value)[0]!.id };
  expect(operationFor(full, "list-excel-worksheets")!.args.parse(book)).toEqual(book);
  const childrenDetail = search(c, "pk", "p", full, { operation: "list-folder-files" });
  if (!("outputs" in childrenDetail)) throw Error();
  const link = childrenDetail.outputs.find(link => link.operation === "list-excel-worksheets")!;
  expect(link).toEqual({ field: "value[].id", operation: "list-excel-worksheets", argument: "driveItemId" });
  const sheets = search(c, "pk", "p", full, { operation: link.operation });
  expect(sheets).toMatchObject({ outputs: expect.arrayContaining([
    { operation: "get-excel-range", field: "value[].id", argument: "workbookWorksheetId" },
  ]) });
  const worksheet = "{00000000-0000-0000-0000-000000000000}";
  const result = directResult("list-excel-worksheets", { value: [{ id: worksheet }] });
  const range = { ...book, workbookWorksheetId: rows.parse(result.value)[0]!.id, address: "B1:C2" };
  const schema = operationFor(full, "get-excel-range")!.args;
  expect(schema.parse(range)).toEqual(range);
  expect(schema.safeParse({ ...range, driveId: worksheet }).success).toBe(false);
  expect(schema.safeParse({ ...range, workbookWorksheetId: "{../}" }).success).toBe(false);
});

test("Graph limits apply to schemas and runtime validation", () => {
  const channel = operationFor(full, "list-channel-messages")!;
  const args = { teamId: "team", channelId: "channel" };
  expect(channel.args.safeParse({ ...args, top: 51 }).success).toBe(false);
  expect(channel.args.safeParse({ ...args, top: 50 }).success).toBe(true);
  expect(channel.schema.properties?.top).toMatchObject({ maximum: 50 });
  const replies = operationFor(full, "list-channel-message-replies")!;
  expect(replies.schema.properties?.top).toMatchObject({ maximum: 50 });
  expect(replies.args.safeParse({ ...args, chatMessageId: "post", top: 51 }).success).toBe(false);
  const chat = operationFor(full, "list-chat-messages")!;
  expect(chat.schema.properties).not.toHaveProperty("skip");
  expect(chat.args.safeParse({ chatId: "chat", skip: 1 }).success).toBe(false);
  const messages = operationFor(full, "list-mail-messages")!;
  expect(messages.args.safeParse({ search: "budget", skip: 0 }).success).toBe(false);
  expect(messages.schema).toMatchObject({ not: { required: ["search", "skip"] } });
});

test("a site drive must come from that site even with a second files grant", () => {
  const operation = "get-sharepoint-site-drive-by-id";
  for (const tools of [[operation, "list-sharepoint-site-drives", "search-sharepoint-sites"], full]) {
    expect(search(c, "pk", "p", tools, { operation })).toMatchObject({
      inputs: [
        { argument: "siteId", operation: "search-sharepoint-sites" },
        { argument: "driveId", operation: "list-sharepoint-site-drives", field: "value[].id" },
      ],
    });
    expect(search(c, "pk", "p", tools, { operation: "list-sharepoint-site-drives" })).toMatchObject({
      required: ["siteId"], outputs: expect.arrayContaining([expect.objectContaining({ operation, argument: "driveId" })]),
    });
  }
});
