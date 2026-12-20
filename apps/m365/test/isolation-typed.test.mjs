import assert from "node:assert/strict";
import test from "node:test";
import { createDocument, documentMime } from "@m365mcp/graph/src/documents.ts";
import { Miniflare, convertV4MiniflareOptions, Response } from "miniflare";
import { evidenceReads, extraReads } from "@m365mcp/graph/src/registry.ts";
import { rights } from "@m365mcp/graph/src/mail.ts";
import { buildWorker } from "../../../scripts/guest.mjs";
import { bridge, program } from "../src/bridge.ts";
import { PROGRAM_SEAL } from "../src/program-version.ts";
import { canProgramRead, canRun, canRunPrograms, programAccess, programPermissions,
  programRight, programSupported } from "../src/program-policy.ts";

const selected = extraReads.filter(programSupported);
const direct = selected.map(c => c.right);
const permissions = programPermissions(selected);
const grant = { rights: [...direct, ...permissions] };
const task = "tasks.todo.task";

test("each topic needs its exact program opt-in, selected reads and reachable producers", () => {
  assert.equal(selected.length, 184);
  const full = { rights: [...extraReads.map(c => c.right), ...permissions] };
  assert.equal(permissions.some(r => r.id === "calendar.shared.programs"), false);
  for (const op of [
    "files.drive.root.search", "sharepoint.sites.search", "sharepoint.sites.get", "sharepoint.items.title",
    "calendar.shared.calendars", "sharepoint.columns.listColumn", "sharepoint.columns.siteColumn",
    "sharepoint.columns.listTypeColumn", "sharepoint.columns.siteTypeColumn", "sharepoint.pages.parts",
    "sharepoint.pages.verticalParts", "sharepoint.pages.columnParts", "sharepoint.pages.part", "sharepoint.pages.position",
  ]) {
    assert.equal(programSupported(extraReads.find(c => c.right.id === op)), false);
    assert.equal(canProgramRead(full, op, selected, extraReads), false);
  }
  const offline = evidenceReads.find(c => c.right.id === "files.textDownload");
  assert.ok(offline);
  assert.equal(extraReads.includes(offline), false);
  assert.equal(programSupported(offline), false);
  assert.equal(permissions.length, 47);
  assert.equal(canRun(grant), false);
  assert.equal(canRunPrograms(grant), false);
  assert.equal(canRunPrograms(grant, selected), true);
  assert.equal(canRunPrograms({ rights: direct }, selected), false);
  assert.equal(canRunPrograms({ rights: permissions }, selected), false);
  assert.equal(canProgramRead({ rights: [...direct, ...rights, programRight] }, task, selected), false);
  assert.equal(canProgramRead(grant, "mail.unread", selected), false);
  const active = programAccess(selected);
  for (const { operation: { op, topic } } of selected) {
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
      pageExpiry: () => Infinity,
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

test("all reviewed names preserve typed arguments, effective scope, projected pages and exact dispatch authority", async () => {
  const configured = programAccess(selected);
  for (const contract of selected) {
    const { operation: { op, example }, right } = contract;
    assert.equal(programSupported({ ...contract, right: { ...right, limits: "changed" } }), false);
    assert.equal(programSupported({ ...contract, right: { ...right, revision: "new" } }), false);
    assert.ok(program.safeParse({ rev: "r", reads: [op], code: "return {data:1}" }).success);
    const controller = new AbortController();
    const page = { items: [{ projected: op }], complete: true };
    let dispatched = 0;
    const active = {
      ...grant, recheck() {}, dispatch(id, prepare) {
        assert.equal(id, op);
        dispatched++;
        return prepare("fixture")();
      },
    };
    const host = bridge(active, {
      pageExpiry: () => Infinity,
      async read(inner, name, args, cursor, signal) {
        assert.deepEqual([name, args, cursor, signal], [op, example, undefined, controller.signal]);
        assert.ok(inner.rights.every(r => r.effect === "read" && !r.mode));
        return inner.dispatch(name, () => async () => page);
      },
    }, [op], controller, Date.now() + 5000, configured);
    assert.equal(await host.read(JSON.stringify({ op, args: example })), JSON.stringify(page));
    assert.equal(dispatched, 1);
  }
});

test("the earliest page expiry limits further calls and final release, including a changed issuer", async t => {
  const op = "tasks.todo.task";
  const configured = programAccess(selected);
  const request = JSON.stringify({ op, args: {} });
  let now = 100;
  t.mock.method(Date, "now", () => now);
  for (const expired of [true, false]) {
    const active = { ...grant, recheck() {} };
    const bounds = [];
    const host = bridge(active, {
      pageExpiry: () => bounds.length === 1 ? 110 : 150,
      async read(_grant, _op, _args, _cursor, _signal, limit) {
        bounds.push(limit);
        return { items: [], complete: true };
      },
    }, [op], new AbortController(), 5000, configured);
    now = 100;
    await host.read(request);
    await host.read(request);
    if (expired) now = 110;
    else active.rights = active.rights.filter(r => r.id !== "tasks.todo.lists");
    assert.throws(() => host.result('{"data":1}'));
    await assert.rejects(host.read(request));
    assert.deepEqual(bounds, [Infinity, 110]);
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
const programReads = extraReads.filter(programSupported);
const reads = [...programReads, ...extraReads.filter(c =>
  ["files.drive.root.get", "files.drive.root.byName.get"].includes(c.right.id))];
const selected = { reads, programReads };
const active = [...reads.map(c => c.right), ...programPermissions(programReads), ...rights, programRight];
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
      identity: { tid:"00000000-0000-0000-0000-000000000001", oid:"test" }, clientId:"test", lineage, generation:1,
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
const siteId = "00000000-0000-0000-0000-000000000002", webId = "00000000-0000-0000-0000-000000000003";
const sharepointIds = { tenantId: "00000000-0000-0000-0000-000000000001",
  listId: "00000000-0000-0000-0000-000000000004", siteId, webId };
const file = { id: "item", name: "notes.txt", file: { mimeType: "text/plain" }, size: 8,
  parentReference: { driveId: "b!drive", id: "folder" }, sharepointIds, eTag: "HiddenTag", cTag: "HiddenVersion" };
const folder = { id: "HiddenFolder", displayName: "Inbox", wellKnownName: "inbox" };
const message = { id: "HiddenMessage", parentFolderId: folder.id, subject: "Subject", isRead: true, isDraft: false };
const rows = {
  "/mailFolders": [folder],
  "/mailFolders/HiddenFolder": { ...folder, isHidden: false, childFolderCount: 0, totalItemCount: 1, unreadItemCount: 0 },
  "/mailFolders/HiddenFolder/messages": [message],
  "/mailFolders/HiddenFolder/messages/HiddenMessage": message,
  "/mailFolders/HiddenFolder/messages/HiddenMessage/attachments": [{ id: "HiddenAttachment", name: "file.txt",
    isInline: false, contentType: "text/plain", size: 4, contentBytes: "HiddenContent" }],
  "/presence": { availability: "Available", activity: "Available" },
  "/sites/root": { id: "example.sharepoint.com," + siteId + "," + webId, displayName: "Example", sharepointIds },
  "/onenote/notebooks": [{ id: "HiddenBook", displayName: "Notes", isShared: false, isDefault: true, userRole: "Owner" }],
  "/onlineMeetings": [{ id: "HiddenMeeting", subject: "Update", startDateTime: null, endDateTime: null,
    allowedPresenters: null, allowRecording: false, allowTranscription: true, recordAutomatically: false,
    joinMeetingIdSettings: { joinMeetingId: "12345678", passcode: "HiddenPasscode" } }],
  "/outlook/masterCategories": [{ id: "category", displayName: "Work", color: "preset0" }],
  "/calendar/getSchedule": [{ scheduleId: "room@example.org", availabilityView: "0".repeat(48), scheduleItems: ["HiddenEvent"] }],
  "/drives": [{ id: "b!drive", driveType: "business", owner: { user: { id: "test" } }, name: "Drive" }],
  "/drives/b!drive/root/children": [file],
  "/drives/b!drive/items/item": file,
  "/planner/plans": [{ id: "HiddenPlan", title: "Plan", createdDateTime: null }],
  "/planner/plans/HiddenPlan/goals": [{ id: "HiddenGoal", planId: "HiddenPlan", displayName: "Goal",
    status: "inProgress", priority: null, startDate: null, finishDate: null }],
  "/drives/b!drive/items/item/versions": [{ id: "2.0", size: 4 }],
  "/onlineMeetings/HiddenMeeting/attendanceReports": [{ id: "HiddenReport", meetingStartDateTime: null,
    meetingEndDateTime: null, totalParticipantCount: 1 }],
  "/onlineMeetings/HiddenMeeting/attendanceReports/HiddenReport/attendanceRecords": [{
    id: "HiddenAttendance", role: "Attendee", identity: { displayName: "Guest" },
    totalAttendanceInSeconds: 60, attendanceIntervals: [],
  }],
  "/calendarGroups": [group], "/calendarGroups/HiddenGroup": group,
  "/calendar": { id: "HiddenCalendar", name: "Default", color: "auto" },
  "/calendar/events": [{ id: "HiddenEvent", subject: "Breakfast", start: event, end: event, type: "singleInstance",
    isAllDay: false, isCancelled: false }],
  "/contacts": [contact], "/contacts/HiddenContact": { ...contact, jobTitle: "Sales", emailAddresses: [], businessPhones: [], mobilePhone: null },
  "/todo/lists/HiddenList/tasks/HiddenTask/linkedResources": [
    { id: "HiddenLink", displayName: "https://HiddenLabel.invalid", applicationName: "Docs", webUrl: "HiddenUrl" },
  ],
  "/todo/lists/HiddenList/tasks/HiddenTask/linkedResources/HiddenLink": {
    id: "HiddenLink", displayName: "Meeting notes", applicationName: "<b>HiddenApp</b>", externalId: "HiddenId",
  },
  "/todo/lists": [list], "/todo/lists/HiddenList": list, "/todo/lists/HiddenList/tasks": [item],
  "/todo/lists/HiddenList/tasks/HiddenTask": { ...item, startDateTime: null, completedDateTime: null, isReminderOn: false },
};

async function setup(t, override) {
  const { modules } = await buildWorker({ stdin: { contents: worker, resolveDir: import.meta.dirname } });
  const requests = [];
  const runtime = new Miniflare(convertV4MiniflareOptions({
    cf: false, host: "127.0.0.1", workers: [{
      name: "typed", modules, compatibilityDate: "2026-12-17",
      compatibilityFlags: ["nodejs_compat", "rpc_dispose_cancels_call", "enable_abortsignal_rpc"],
      workerLoaders: { LOADER: {} }, durableObjects: { DO: { className: "Authority", useSQLite: true } },
      bindings: { PROGRAMS_VERIFIED: PROGRAM_SEAL, PROGRAMS_MONTHLY_LIMIT: "100" },
      async outboundService(request) {
        requests.push(request.url);
        const url = new URL(request.url);
        const path = decodeURIComponent(url.pathname).replace(/^\/(v1\.0|beta)(\/me)?\//, "/");
        assert.equal(request.method, path === "/calendar/getSchedule" ? "POST" : "GET");
        assert.equal(url.origin, "https://graph.microsoft.com");
        assert.equal(request.headers.get("Authorization"), "Bearer fixture");
        const custom = override?.(path, request);
        if (custom) return custom;
        if (path === "/calendar/getSchedule") {
          const body = await request.json();
          assert.deepEqual(body.schedules, ["room@example.org"]);
          assert.equal(body.availabilityViewInterval, 30);
        }
        if (path === "/drives/b!drive/items/item/contentStream") {
          assert.equal(request.headers.get("Range"), "bytes=1-4");
          return new Response("bcde", { status: 206, headers: { "Content-Range": "bytes 1-4/8", "Content-Type": "text/plain" } });
        }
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
    assert.doesNotMatch(text, /Hidden[A-Z]|graph.microsoft.com|files.1drv.com|sharepointIds|owner|scheduleItems|@odata/);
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
  const linked = await run(["tasks.todo.references", "tasks.todo.reference"], `
    const args = ${JSON.stringify({ todoListId, todoTaskId })};
    const page = await read("tasks.todo.references", args);
    const detail = await read("tasks.todo.reference", { ...args, referenceId: page.items[0].id });
    return {data:[page.items[0], detail.items[0]]};`);
  assert.deepEqual(linked.coverage, { calls: 2, complete: true });
  const referenceId = linked.data[0].id;
  assert.match(referenceId, /^ref_/);
  assert.deepEqual(linked.data, [
    { id: referenceId, displayName: null, applicationName: "Docs" },
    { id: referenceId, displayName: "Meeting notes", applicationName: null },
  ]);
  for (const op of ["teams.presence", "sharepoint.sites.root", "onenote.notebooks", "calendar.availability.schedule",
    "mail.categories.list", "files.drives.list"]) await compare(op, selected.find(c => c.right.id === op).operation.example);
  await compare("meetings.online.find", { joinMeetingId: "12345678" });
  assert.equal(seen.size, 17);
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
  for (const name of ["search.permitted", "mail.send", "tasks.todo.delete", "https://graph.microsoft.com", "excel.worksheets.list", "files.textDownload"]) {
    assert.ok((await run([name], "return {data:1}")).error);
    assert.ok((await run([op], 'return {data:await read(' + JSON.stringify(name) + ',{})}')).error);
  }
  for (const reads of [[op], [op, "mail.unread"]]) {
    assert.ok((await run(reads, 'return {data:1,proposal:{op:"mail.send",args:{},intentId:"intent"}}')).error);
  }
  assert.equal(requests.length, before);
});

test("Planner goal references are opaque and never enable guest goal detail", async t => {
  const { run, direct, requests } = await setup(t);
  const plannerPlanId = (await direct("tasks.planner.plans", {})).items[0].id;
  const op = "tasks.planner.goals";
  const call = 'return {data:await read("tasks.planner.goals",' + JSON.stringify({ plannerPlanId }) + ')}';
  const result = await run([op], call);
  const goal = result.data.items[0];
  assert.match(goal.id, /^ref_/);
  assert.equal(goal.displayName, "Goal");
  const before = requests.length;
  assert.ok((await run([op], call, { denied: "tasks.planner.plans" })).error);
  assert.ok((await run(["tasks.planner.goal"],
    'return {data:await read("tasks.planner.goal",' + JSON.stringify({ plannerGoalId: goal.id }) + ')}')).error);
  assert.equal(requests.length, before);
});

test("programs receive protected version references and no attendance record IDs", async t => {
  const { direct, run, requests } = await setup(t);
  const driveId = (await direct("files.drives.list", {})).items[0].id;
  const driveItemId = (await direct("files.drive.root.children.list", { driveId })).items[0].id;
  const meetingId = (await direct("meetings.online.find", { joinMeetingId: "12345678" })).items[0].id;
  const reportId = (await direct("meetings.attendance.reports", { meetingId })).items[0].id;
  for (const [op, args, producer] of [
    ["files.drive.item.versions.list", { driveId, driveItemId }, "files.drives.list"],
    ["meetings.attendance.records", { meetingId, reportId }, "meetings.attendance.reports"],
  ]) {
    const code = "return {data:await read(" + JSON.stringify(op) + "," + JSON.stringify(args) + ")}";
    const before = requests.length;
    assert.ok((await run([op], code, { denied: producer })).error);
    assert.equal(requests.length, before);
    const { data } = await run([op], code);
    assert.equal(data.items.length, 1);
    if (op === "meetings.attendance.records") {
      assert.deepEqual(data.items[0], { role: "Attendee", identity: { displayName: "Guest" },
        totalAttendanceInSeconds: 60, attendanceIntervals: [] });
    } else {
      assert.equal(data.items[0].size, 4);
      assert.match(data.items[0].id, /^ref_/);
    }
  }
});

test("bounded file helpers share all attempts and partial ranges cannot establish complete coverage", async t => {
  const { direct, requests, run } = await setup(t);
  const driveId = (await direct("files.drives.list", {})).items[0].id;
  const driveItemId = (await direct("files.drive.root.children.list", { driveId })).items[0].id;
  const args = { driveId, driveItemId, offset: 1, length: 4 };
  const op = "files.textRange";
  const page = await direct(op, args);
  const call = "await read(" + JSON.stringify(op) + "," + JSON.stringify(args) + ")";
  let before = requests.length;
  assert.deepEqual(await run([op], "return {data:" + call + "}"),
    { data: page, coverage: { calls: 1, complete: false } });
  assert.deepEqual(page.items, [{ base64: "YmNkZQ==", mediaType: "text/plain", offset: 1, total: 8 }]);
  assert.equal(requests.length - before, 3);
  before = requests.length;
  for (const denied of [op, "files.drives.list", "files.drive.root.children.list", "files.drive.programs"]) {
    assert.ok((await run([op], "return {data:" + call + "}", { denied })).error);
  }
  assert.equal(requests.length, before);
  assert.ok((await run([op], "for(let i=0;i<3;i++) " + call + "; return {data:true}")).error);
  assert.equal(requests.length - before, 8);
});

test("contentStream rejects ineligible files, redirects, media and lengths without fallback", async t => {
  let mode = "valid";
  const { direct, run, requests } = await setup(t, path => {
    if (path === "/drives" && mode === "personal") {
      return Response.json({ value: [{ ...rows["/drives"][0], driveType: "personal" }] });
    }
    if (path === "/drives/b!drive/root/children" && mode === "tenant") {
      return Response.json({ value: [{ ...file, sharepointIds: { ...sharepointIds, tenantId: webId } }] });
    }
    if (path === "/drives/b!drive/items/item/contentStream") {
      if (mode === "redirect") return Response.redirect("https://different.invalid/opaque", 302);
      if (mode === "media" || mode === "length") return new Response(mode === "length" ? "bcdef" : "bcde", {
        status: 206, headers: { "Content-Range": "bytes 1-4/8", "Content-Type": mode === "media" ? "text/html" : "text/plain" },
      });
    }
  });
  const op = "files.textRange";
  for (const [condition, count] of [["personal", 0], ["tenant", 0], ["range", 0], ["redirect", 2],
    ["media", 2], ["length", 2]]) {
    mode = condition;
    const driveId = (await direct("files.drives.list", {})).items[0].id;
    const driveItemId = (await direct("files.drive.root.children.list", { driveId })).items[0].id;
    const args = { driveId, driveItemId, offset: 1, length: mode === "range" ? 8193 : 4 };
    const before = requests.length;
    const result = await run([op], "return {data:await read(" + JSON.stringify(op) + "," + JSON.stringify(args) + ")}");
    assert.ok(result.error, condition);
    assert.equal(requests.length - before, count, condition);
  }
});

test("a partial projection stays partial even if guest output omits the truncation flag", async () => {
  const op = "files.document.docx";
  const host = bridge({ ...grant, recheck() {} }, {
    pageExpiry: () => Infinity, async read() { return { items: [{ text: "head", truncated: true }], complete: true }; },
  }, [op], new AbortController(), Date.now() + 5000, programAccess(selected));
  await host.read(JSON.stringify({ op, args: {} }));
  assert.deepEqual(host.result('{"data":"ok"}').coverage, { calls: 1, complete: false });
});

test("Office extraction uses three charged Graph calls and returns only the saved projection", async t => {
  const bytes = createDocument("docx", "Synthetic paragraph");
  const doc = { ...file, name: "example.docx", file: { mimeType: documentMime.docx }, size: bytes.length };
  const { direct, run, requests } = await setup(t, path => {
    if (path === "/drives/b!drive/root/children") return Response.json({ value: [doc] });
    if (path === "/drives/b!drive/items/item") return Response.json(doc);
    if (path === "/drives/b!drive/items/item/contentStream") return new Response(new Uint8Array(bytes),
      { headers: { "Content-Type": documentMime.docx } });
  });
  const driveId = (await direct("files.drives.list", {})).items[0].id;
  const driveItemId = (await direct("files.drive.root.children.list", { driveId })).items[0].id;
  const op = "files.document.docx", args = { driveId, driveItemId };
  const page = await direct(op, args);
  const before = requests.length;
  const code = "return {data:await read(" + JSON.stringify(op) + "," + JSON.stringify(args) + ")}";
  assert.deepEqual(await run([op], code, { denied: "files.drive.programs" }), { data: page, coverage: { calls: 1, complete: true } });
  assert.deepEqual(page.items, [{ format: "docx", text: "Synthetic paragraph", truncated: false, source: "body paragraphs" }]);
  assert.equal(requests.length - before, 3);
  assert.ok((await run([op], code, { denied: "files.drive.root.children.list" })).error);
  assert.equal(requests.length - before, 3);
});

test("typed Outlook attachments require their complete producer chain and charge both parent checks", async t => {
  let checks = 0, moved = false;
  const { direct, run, requests } = await setup(t, (path, request) => {
    if (path !== "/mailFolders/HiddenFolder/messages/HiddenMessage") return;
    assert.equal(new URL(request.url).searchParams.get("$select"), "id,parentFolderId");
    if (moved && ++checks === 2) return Response.json({ ...message, parentFolderId: "other" });
  });
  const root = (await direct("mail.folders.targets", {})).items[0].id;
  const folderId = (await direct("mail.folders.get", { folderId: root })).items[0].id;
  const messages = await run(["mail.folders.messages"],
    'return {data:await read("mail.folders.messages",' + JSON.stringify({ folderId }) + ')}');
  const messageId = messages.data.items[0].id;
  assert.match(messageId, /^ref_/);
  const op = "mail.attachments.inFolder", args = { folderId, messageId };
  const page = await direct(op, args);
  const call = "await read(" + JSON.stringify(op) + "," + JSON.stringify(args) + ")";
  const code = "return {data:" + call + "}";
  let before = requests.length;
  for (const denied of ["mail.folders.targets", "mail.folders.get", "mail.folders.messages", op, "mail.attachments.programs"]) {
    assert.ok((await run([op], code, { denied })).error);
  }
  assert.equal(requests.length, before);
  const result = await run([op], code, { denied: "mail.folders.programs" });
  assert.deepEqual(result.coverage, { calls: 1, complete: true });
  assert.match(result.data.items[0].id, /^ref_/);
  result.data.items[0].id = page.items[0].id;
  assert.deepEqual(result.data, page);
  assert.equal(requests.length - before, 3);
  before = requests.length;
  assert.ok((await run([op], "for(let i=0;i<3;i++) " + call + "; return {data:true}")).error);
  assert.equal(requests.length - before, 8);
  moved = true;
  assert.ok((await run([op], code)).error);
  assert.equal(checks, 2);
});

const byName = "files.drive.root.byName.get", listing = "files.drive.root.children.list";
const metadata = "files.drive.item.get";

test("filename lookup stays direct-only and cannot replace program listing authority", () => {
  const lookup = extraReads.find(c => c.right.id === byName);
  assert.equal(programSupported(lookup), false);
  assert.equal(program.safeParse({ rev: "r", reads: [byName], code: "return {data:1}" }).success, false);
  const consumers = selected.filter(c => c.right.requiresAny?.some(group => group.includes(byName)));
  assert.deepEqual(consumers.map(c => c.right.id).sort(), [
    "files.document.docx", "files.document.pptx", "files.document.xlsx", metadata, "files.textRange",
  ]);
  const previous = new Map([
    ["files.drive.programs", "oJ0Cd1mU0F-UEIj824bnqHetNq1mJIN-UgWRrTEt-3U"],
    ["files.document.programs", "-PverYgD1XbyUG9aaibqOzeRFd2JTXCnNvWXW5G5GwI"],
  ]);
  assert.deepEqual(permissions.filter(r => r.requiresRights).map(r => [r.id, ...r.requiresRights]),
    [...previous.keys()].map(id => [id, listing]));
  assert.equal(permissions.find(r => r.id === "files.drives.programs").revision,
    "TvkhljDD2PC8Ask_d_L7VRBAVDTUa9_36nVwyDJWCvQ");
  const access = programAccess(selected, extraReads);
  const all = [...extraReads.map(c => c.right), ...permissions];
  const full = access({ rights: all });
  assert.equal(full.direct.has(byName), false);
  const withoutListing = access({ rights: all.filter(r => r.id !== listing) });
  const stale = access({ rights: all.map(r => previous.has(r.id) ? { ...r, revision: previous.get(r.id) } : r) });
  for (const { right } of consumers) {
    assert.equal(right.revision, "2");
    assert.ok(full.has(right.id));
    assert.equal(withoutListing.has(right.id), false);
    assert.equal(stale.has(right.id), false);
  }
  assert.ok(stale.has("files.drives.list"));
});

test("only listing-issued file references reach Graph from programs, even with both grants", async t => {
  const root = { id: "root", root: {}, folder: {}, parentReference: { driveId: "b!drive" }, sharepointIds };
  let saved;
  const { run, direct, requests } = await setup(t, path => {
    if (path === "/drive/root") return Response.json(root);
    if (path === "/drives/b!drive/root/children") return Response.json({ value: [saved] });
    if (path === "/drives/b!drive/items/item" || path === "/drives/b!drive/root:/" + saved?.name) return Response.json(saved);
  });
  const driveId = (await direct("files.drives.list", {})).items[0].id;
  const driveItemId = (await direct("files.drive.root.get", { driveId })).items[0].id;
  const call = (op, args) => "return {data:await read(" + JSON.stringify(op) + "," + JSON.stringify(args) + ")}";
  for (const ext of ["txt", "docx", "pptx", "xlsx"]) {
    const name = "notes." + ext;
    saved = { ...file, name, file: { mimeType: documentMime[ext] ?? "text/plain" },
      parentReference: { driveId: "b!drive", id: root.id, path: "/drives/b!drive/root:", siteId } };
    const named = (await direct(byName, { driveId, driveItemId, name })).items[0].id;
    const args = { driveId, driveItemId: named };
    assert.equal((await direct(metadata, args)).items[0].name, name);
    const listed = (await direct(listing, { driveId })).items[0].id;
    assert.notEqual(listed, named);
    const visible = { driveId, driveItemId: listed };
    assert.equal((await run([metadata], call(metadata, visible))).data.items[0].name, name);
    const op = ext === "txt" ? "files.textRange" : "files.document." + ext;
    const input = ext === "txt" ? { ...args, offset: 1, length: 4 } : args;
    if (ext === "txt") assert.equal((await direct(op, input)).items[0].base64, "YmNkZQ==");
    const before = requests.length;
    assert.ok((await run([metadata], call(metadata, args))).error);
    assert.ok((await run([op], call(op, input))).error);
    assert.ok((await run([op], "return {data:1}", { denied: listing })).error);
    if (ext === "txt") {
      for (const name of ["notes.txt", "../other.txt", "https://other.invalid/file.txt"]) {
        assert.ok((await run([byName], call(byName, { driveId, driveItemId, name }))).error);
        assert.ok((await run([metadata], call(metadata, { ...visible, name }))).error);
      }
    }
    assert.equal(requests.length, before, op);
  }
});
