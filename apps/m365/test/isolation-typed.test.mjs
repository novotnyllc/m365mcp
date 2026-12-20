import assert from "node:assert/strict";
import test from "node:test";
import { Miniflare, convertV4MiniflareOptions, Response } from "miniflare";
import { extraReads } from "@m365mcp/graph/src/registry.ts";
import { rights } from "@m365mcp/graph/src/mail.ts";
import { buildWorker } from "../../../scripts/guest.mjs";
import { bridge } from "../src/bridge.ts";
import { PROGRAM_SEAL } from "../src/program-version.ts";
import { canProgramRead, canRun, canRunPrograms, programAccess, programPermissions,
  programRight, programSupported } from "../src/program-policy.ts";

const selected = extraReads.filter(programSupported);
const direct = selected.map(c => c.right);
const permissions = programPermissions(selected);
const grant = { rights: [...direct, ...permissions] };
const task = "tasks.todo.task";

test("each topic needs its exact program opt-in, selected reads and reachable producers", () => {
  assert.equal(selected.length, 10);
  assert.equal(permissions.length, 4);
  assert.equal(canRun(grant), false);
  assert.equal(canRunPrograms(grant), false);
  assert.equal(canRunPrograms(grant, selected), true);
  assert.equal(canRunPrograms({ rights: direct }, selected), false);
  assert.equal(canRunPrograms({ rights: permissions }, selected), false);
  assert.equal(canProgramRead({ rights: [...direct, ...rights, programRight] }, task, selected), false);
  assert.equal(canProgramRead(grant, "mail.unread", selected), false);
  for (const { operation: { op, topic } } of selected) {
    const active = programAccess(selected);
    assert.ok(active(grant).has(op));
    for (const id of [op, topic + ".programs"]) {
      for (const patch of [undefined, { mode: "other" }, { limits: "wrong" }, { effect: "write" },
        { revision: "old" }, { scopes: ["other"] }]) {
        const limited = grant.rights.flatMap(r => r.id !== id ? [r] : patch ? [{ ...r, ...patch }] : []);
        assert.equal(active({ rights: limited }).has(op), false, id);
      }
    }
  }
  for (const producer of ["tasks.todo.lists", "tasks.todo.tasks"]) {
    assert.equal(canProgramRead({ rights: grant.rights.filter(r => r.id !== producer) }, task, selected), false);
  }
  const onlyTask = selected.filter(c => c.right.id === task);
  assert.throws(() => programAccess(onlyTask, []));
  const subset = { rights: [...direct, ...programPermissions(onlyTask)] };
  assert.equal(canProgramRead(subset, task, onlyTask, selected), true);
  assert.equal(canProgramRead(subset, "tasks.todo.tasks", onlyTask, selected), false);
  assert.equal(canProgramRead(subset, task, selected), false);
  assert.equal(canProgramRead(grant, task, selected.toReversed()), true);
  assert.throws(() => programPermissions([selected[0], selected[0]]));
  for (const unsupported of extraReads.filter(c => !programSupported(c))) {
    assert.throws(() => programPermissions([unsupported]));
  }
});

test("typed and mail dispatch share budgets and recheck effective access after I/O", async () => {
  const op = "calendar.personal.events";
  const configured = programAccess(selected);
  const request = op => JSON.stringify({ op, args: {} });
  for (const cause of ["removed", "wrong authority", "attempts", "bytes"]) {
    let starts = 0;
    const active = {
      rights: [...grant.rights, ...rights, programRight], recheck() {},
      dispatch(_id, prepare) { return prepare("fixture")(); },
    };
    const controller = new AbortController();
    const host = bridge(active, {
      async read(inner, name) {
        const id = cause === "wrong authority" ? "mail.send" : name === op ? op : "mail.read";
        for (let i = 0; i < (cause === "attempts" ? 3 : 1); i++) {
          await inner.dispatch(id, () => async () => { starts++; });
        }
        if (cause === "removed") active.rights = active.rights.filter(r => r.id !== "calendar.personal.programs");
        return { items: [{ title: "x".repeat(cause === "bytes" ? 33000 : 0) }], complete: true };
      },
    }, [op, "mail.unread"], controller, Date.now() + 5000, configured);
    await assert.rejects(async () => {
      for (let i = 0; i < 8; i++) await host.read(request(i % 2 ? "mail.unread" : op));
    }, { code: "unavailable" });
    assert.equal(controller.signal.aborted, true);
    assert.throws(() => host.result('{"data":"hidden"}'));
    assert.equal(starts, { removed: 1, "wrong authority": 0, attempts: 8, bytes: 4 }[cause]);
  }
});

const worker = `
import { DurableObject } from "cloudflare:workers";
import { extraReads } from "@m365mcp/graph/src/registry.ts";
import { rights } from "@m365mcp/graph/src/mail.ts";
import { MailReader } from "@m365mcp/graph/src/transport.ts";
import { guestModules } from "../src/guest-modules.ts";
import { programs } from "../src/loader.ts";
import { programPermissions, programRight, programSupported } from "../src/program-policy.ts";
const reads = extraReads.filter(programSupported);
const selected = { reads, programReads: reads };
const active = [...reads.map(c => c.right), ...programPermissions(reads), ...rights, programRight];
export class Authority extends DurableObject {
  pages = new Map();
  reader = new MailReader(() => ({
    get: (_, key) => this.pages.get(key),
    put: (_, value, expires, check) => {
      check();
      const key = crypto.randomUUID();
      this.pages.set(key, value);
      return key;
    },
  }), this.ctx.storage.sql, reads);
  runtime = programs(this.ctx.storage, this.env, this.reader, guestModules, undefined, selected);
  async fetch(request) {
    const { input, read, denied, lineage = "first" } = await request.json();
    const grant = {
      identity: { tid:"fixture", oid:"test" }, clientId:"test", lineage, generation:1,
      revision:1, rev:"r", policyVersion:"v1", rights:active.filter(r => r.id !== denied),
      recheck() {}, dispatch(id, prepare) {
        if (!this.rights.some(r => r.id === id && r.effect === "read" && !r.mode)) throw Error();
        return prepare("fixture")();
      },
    };
    try {
      const result = read ? await this.reader.read(grant, ...read) :
        await this.runtime.run(grant, input, request.signal);
      return Response.json(result);
    } catch (error) {
      return Response.json({error:error.code ?? "unexpected"});
    }
  }
}
export default { fetch(request, env) { return env.DO.getByName("test").fetch(request); } };`;

const group = { id: "HiddenGroup", name: "Team" };
const contact = { id: "HiddenContact", displayName: "Sam", companyName: null };
const list = { id: "HiddenList", displayName: "Tasks", isOwner: true, isShared: false, wellknownListName: "none" };
const item = { id: "HiddenTask", title: "Draft", status: "notStarted", importance: "high", dueDateTime: null };
const event = { dateTime: "2026-12-21T08:00:00", timeZone: "UTC" };
const rows = {
  "/calendarGroups": [group], "/calendarGroups/HiddenGroup": group,
  "/calendar": { id: "HiddenCalendar", name: "Default", color: "auto" },
  "/calendar/events": [{ id: "HiddenEvent", subject: "Breakfast", start: event, end: event, type: "singleInstance",
    isAllDay: false, isCancelled: false }],
  "/contacts": [contact], "/contacts/HiddenContact": { ...contact, jobTitle: "Sales", emailAddresses: [], businessPhones: [], mobilePhone: null },
  "/todo/lists": [list], "/todo/lists/HiddenList": list, "/todo/lists/HiddenList/tasks": [item],
  "/todo/lists/HiddenList/tasks/HiddenTask": { ...item, startDateTime: null, completedDateTime: null, isReminderOn: false },
};

async function setup(t) {
  const { modules } = await buildWorker({ stdin: { contents: worker, resolveDir: import.meta.dirname } });
  const requests = [];
  const runtime = new Miniflare(convertV4MiniflareOptions({
    cf: false, host: "127.0.0.1", workers: [{
      name: "typed", modules, compatibilityDate: "2026-12-17",
      compatibilityFlags: ["nodejs_compat", "rpc_dispose_cancels_call", "enable_abortsignal_rpc"],
      workerLoaders: { LOADER: {} }, durableObjects: { DO: { className: "Authority", useSQLite: true } },
      bindings: { PROGRAMS_VERIFIED: PROGRAM_SEAL, PROGRAMS_MONTHLY_LIMIT: "100" },
      outboundService(request) {
        requests.push(request.url);
        const url = new URL(request.url);
        assert.equal(request.method, "GET");
        assert.equal(url.origin, "https://graph.microsoft.com");
        const path = url.pathname.slice("/v1.0/me".length);
        const data = rows[path];
        assert.ok(data, path);
        const inject = row => ({ ...row, extra: "HiddenColumn", body: "HiddenBody" });
        if (!Array.isArray(data)) return Response.json(inject(data));
        if (path === "/calendarGroups" && !url.searchParams.has("$skip")) {
          url.searchParams.set("$skip", "1");
          return Response.json({ value: data.map(inject), "@odata.nextLink": url.href });
        }
        return Response.json({ value: data.map(inject) });
      },
    }],
  }));
  t.after(() => runtime.dispose());
  async function invoke(body) {
    const response = await runtime.dispatchFetch("https://fixture.invalid/", { method: "POST", body: JSON.stringify(body) });
    const text = await response.text();
    assert.doesNotMatch(text, /Hidden|graph.microsoft.com/);
    return JSON.parse(text);
  }
  const run = (reads, code, options) => invoke({ input: { rev: "r", reads, code }, ...options });
  return { requests, run, direct: (...read) => invoke({ read }) };
}

test("the disposable interpreter matches direct projected pages, including sealed cursors and producer references", async t => {
  const { run, direct, requests } = await setup(t);
  const seen = new Set();
  const normalize = value => JSON.stringify(value).replace(/ref_[\w-]+\.[\w-]+/g, "ref");
  async function compare(op, args = {}) {
    seen.add(op);
    const page = await direct(op, args);
    const result = await run([op], "return {data:await read(" + JSON.stringify(op) + "," + JSON.stringify(args) + ")}");
    assert.ok(page.items?.length, op);
    assert.deepEqual(result.coverage, { calls: 1, complete: page.complete });
    const { cursor, ...expected } = page;
    const { cursor: next, ...observed } = result.data;
    assert.equal(!!cursor, !!next);
    assert.equal(normalize(observed), normalize(expected));
    return page.items[0].id;
  }
  const calendarGroupId = await compare("calendar.groups.list");
  await compare("calendar.groups.get", { calendarGroupId });
  await compare("calendar.personal.default");
  await compare("calendar.personal.events");
  const contactId = await compare("people.contacts.list");
  await compare("people.contacts.get", { contactId });
  const todoListId = await compare("tasks.todo.lists");
  await compare("tasks.todo.list", { todoListId });
  const todoTaskId = await compare("tasks.todo.tasks", { todoListId });
  await compare("tasks.todo.task", { todoListId, todoTaskId });
  assert.deepEqual(seen, new Set(selected.map(c => c.right.id)));
  const both = await run(["calendar.groups.list", "calendar.groups.get"], `
    const page = await read("calendar.groups.list", {});
    const next = await read("calendar.groups.list", {}, page.cursor);
    const group = await read("calendar.groups.get", {calendarGroupId:next.items[0].id});
    return {data:group.items[0].name}`);
  assert.deepEqual(both, { data: "Team", coverage: { calls: 3, complete: true } });
  const before = requests.length;
  for (const options of [{ lineage: "other" }, { denied: "tasks.todo.lists" }, { denied: "tasks.todo.tasks" }, { denied: "tasks.todo.programs" }]) {
    const result = await run([task], 'return {data:await read("tasks.todo.task",' + JSON.stringify({ todoListId, todoTaskId }) + ')}', options);
    assert.ok(result.error);
  }
  const op = "calendar.personal.default";
  for (const name of ["search.permitted", "mail.send", "tasks.todo.delete", "https://graph.microsoft.com", "files.drives.list"]) {
    assert.ok((await run([name], "return {data:1}")).error);
    assert.ok((await run([op], 'return {data:await read(' + JSON.stringify(name) + ',{})}')).error);
  }
  for (const reads of [[op], [op, "mail.unread"]]) {
    assert.ok((await run(reads, 'return {data:1,proposal:{op:"mail.send",args:{},intentId:"intent"}}')).error);
  }
  assert.equal(requests.length, before);
});
