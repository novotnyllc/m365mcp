import assert from "node:assert/strict";
import test from "node:test";
import { client, digest, opaque } from "@m365mcp/broker/src/clients.ts";
import { auth, cookie, csrf, fixture, issuer, location, oid, post, resource, tid } from "@m365mcp/broker/test/flow.mjs";
import { baseScopes, delegatedScopes, rights } from "@m365mcp/graph/src/catalog.ts";
import { changes as documentChanges, homeChanges } from "@m365mcp/graph/src/changes/documents.ts";
import { changes as workbookChanges } from "@m365mcp/graph/src/changes/excel.ts";
import { actions } from "@m365mcp/graph/src/changes/mail-actions.ts";
import { driveRootGet, textDownload } from "@m365mcp/graph/src/reads/files.ts";
import { evidenceReads, extraChanges as changes, extraReads as reads } from "@m365mcp/graph/src/registry.ts";
import { createApplication } from "../src/application.ts";
import { describeChoice, groupChoice, renderChoices, review } from "../src/consent.ts";
import { newIntentId } from "../src/effects.ts";
import { release, delegatedScopes as releaseScopes } from "../src/release-selection.ts";
import { compileSelection } from "../src/registration.ts";

const staged = compileSelection({ reads, changes, removal: true });
const all = staged.rights.map(r => r.id);
const lists = "tasks.todo.lists";
const tasks = "tasks.todo.tasks";
const folder = "mail.folders.create";

// Exercise the production broker, graph pipeline, and approval ledger. Only the
// identity provider, network and Durable Object storage are local fixtures.
async function connection(t, selection, ids, graph) {
  const f = fixture(t);
  t.after(() => f.db.db.close());
  const provider = f.upstream.fetch;
  const calls = [];
  f.upstream.fetch = async request => {
    const { origin, pathname, searchParams } = new URL(request.url);
    if (origin !== "https://graph.microsoft.com") return provider(request);
    if (pathname === "/v1.0/me") return Response.json({ id: oid });
    if (pathname === "/v1.0/organization") return Response.json({ value: [{ id: tid }] });
    calls.push(request.method + " " + pathname);
    if (graph) return graph(pathname, searchParams, request);
    if (pathname === "/v1.0/me/messages" || pathname === "/v1.0/me/messages/PrivateMessage") {
      const mail = { id: "PrivateMessage", subject: "Travel", conversationId: "PrivateConversation",
        receivedDateTime: "2026-01-01T00:00:00Z", isRead: true, from: null,
        body: { contentType: "text", content: "message detail" } };
      if (pathname.endsWith("/PrivateMessage")) return Response.json(mail);
      assert.equal(searchParams.get("$search"), '"travel"');
      return Response.json({ value: [mail, mail] });
    }
    if (pathname === "/v1.0/me/notes") return Response.json({ value: [
      { id: "PrivateNote", subject: "Travel", lastModifiedDateTime: null, body: "private body" },
    ] });
    if (pathname === "/v1.0/me/outlook/masterCategories") return Response.json({ value: [
      { id: "PrivateCategory", displayName: "Travel plans", color: "private color" },
      { id: "Other", displayName: "Unrelated", color: "Travel" },
    ] });
    if (pathname === "/v1.0/me/todo/lists") return Response.json({ value: [
      { id: "ListA=", displayName: "Travel", isOwner: true, isShared: false, wellknownListName: "none" },
    ], ...(selection?.search && !searchParams.has("$skip") && { "@odata.nextLink": request.url + "&$skip=1" }) });
    if (pathname === "/v1.0/me/todo/lists/ListA%3D/tasks") return Response.json({ value: [] });
    if (pathname === "/v1.0/me/mailFolders" && request.method === "POST") {
      return Response.json({ ...await request.json(), id: "created" }, { status: 201 });
    }
    assert.fail("Unexpected fixture request");
  };
  Object.assign(f.tenant, { rights: all, approved: staged.delegatedScopes, reviewed: staged.delegatedScopes });
  const env = { ...f.env, BROKER_POLICY: JSON.stringify(f.policy) };
  const start = () => createApplication(f.db, env, () => assert.fail("Guest disabled"), selection);
  let app = start();
  async function submit(page, selected = []) {
    return app.fetch(post(issuer + "/oauth/consent", [
      ["csrf", await csrf(page)], ["decision", "allow"], ...selected.map(id => ["right", id]),
    ], { Cookie: cookie(page), Origin: issuer }));
  }
  const verifier = opaque();
  const query = new URLSearchParams({ ...auth, code_challenge: digest(verifier) });
  const login = await app.fetch(new Request(issuer + "/authorize?" + query));
  const choices = await app.fetch(f.callback(await submit(login)));
  const html = await choices.clone().text();
  assert.equal(html.match(/name="right" value="/g)?.length, (selection?.rights ?? rights).length);
  assert.doesNotMatch(html, /<input\b[^>]*\schecked(?=[\s=/>])/i);
  assert.ok(!html.includes('value="mail.programs"'));
  const review = await submit(choices, ids);
  assert.ok((await review.clone().text()).includes('data-stage="review"'));
  const forward = await app.fetch(f.callback(await submit(review)));
  assert.equal(forward.status, 303);
  const code = new URL(location(forward)).searchParams.get("code");
  const exchange = await app.fetch(post(issuer + "/token", {
    grant_type: "authorization_code", client_id: client, redirect_uri: auth.redirect_uri, resource,
    code, code_verifier: verifier,
  }));
  assert.equal(exchange.status, 200);
  const { access_token } = await exchange.json();
  async function rpc(method, params) {
    const result = await app.fetch(new Request(resource, {
      method: "POST", headers: {
        Accept: "application/json, text/event-stream", "Content-Type": "application/json",
        "MCP-Protocol-Version": "2025-06-18", Authorization: "Bearer " + access_token,
      },
      body: JSON.stringify({ jsonrpc: "2.0", id: 1, method, params }),
    }));
    assert.equal(result.status, 200);
    return (await result.json()).result;
  }
  const { tools } = await rpc("tools/list", {});
  assert.equal(tools.length, 3);
  assert.ok(Buffer.byteLength(JSON.stringify(tools)) <= 5000);
  const discover = async args => (await rpc("tools/call", { name: "microsoft365_discover", arguments: args })).content[0].text;
  const summary = await discover({});
  const rev = /^rev (\S+)/.exec(summary)?.[1];
  assert.ok(rev);
  const execute = async (data, readOnly) => (await rpc("tools/call", {
    name: "microsoft365_execute", arguments: { rev, ...data }, _meta: { "openai/readOnly": readOnly },
  })).content[0].text;
  async function approve(url, inspect = html => assert.ok(html.includes("Travel")), language = "en") {
    const first = await app.fetch(new Request(url));
    const callback = f.callback(await submit(first));
    callback.headers.set("Accept-Language", language);
    const page = await app.fetch(callback);
    inspect(await page.clone().text());
    return submit(page);
  }
  return { calls, tools, discover, summary, execute, approve, restart() { app = start(); } };
}

test("selection preflight rejects duplicates, missing producers, clones and unreviewed or incomplete changes", () => {
  const none = compileSelection({ reads: [], changes: [] });
  assert.deepEqual(none.rights, rights);
  assert.deepEqual(none.delegatedScopes, delegatedScopes);
  assert.deepEqual(staged.delegatedScopes, [...new Set([...baseScopes, ...staged.rights.flatMap(r => r.scopes)])]);
  assert.equal(new Set(all.map(id => id.split(".")[0])).size, 10);
  for (const locale of ["en", "es", "ja"]) {
    for (const choice of staged.rights) {
      const { label, description } = describeChoice(choice, locale);
      assert.ok(label.trim() && description.trim());
    }
  }
  for (const candidates of [[reads[0], reads[0]], [{ ...reads[0] }], [reads.find(c => c.right.id === tasks)]]) {
    assert.throws(() => compileSelection({ reads: candidates, changes: [] }));
  }
  assert.ok(evidenceReads.includes(textDownload) && !release.reads.includes(textDownload));
  assert.ok(!release.programReads.includes(textDownload));
  assert.throws(() => compileSelection({ reads: evidenceReads, changes: [], removal: false }), /Unreviewed registration/);
  assert.throws(() => compileSelection({ reads, changes }), /Removal/);
  assert.throws(() => compileSelection({ reads, changes: [], removal: true }), /Removal/);
  for (const change of documentChanges) {
    assert.throws(() => compileSelection({ reads, changes: [...changes, change], removal: true }), /Unreviewed registration/);
  }
  for (const candidates of [[changes[0], changes[0]], [{ ...changes[0] }], actions]) {
    assert.throws(() => compileSelection({ reads, changes: candidates }));
  }
});

test("home documents and workbook changes require the exact reviewed readers and individual approval", async t => {
  const ids = ["files.drives.list", "files.drive.root.children.list", "files.drive.root.get",
    "files.drive.item.get", "files.textRange", "files.document.docx", "files.document.pptx", "excel.worksheets.list"];
  const sources = reads.filter(c => ids.includes(c.right.id));
  assert.ok(sources.includes(driveRootGet));
  assert.equal(sources.length, ids.length);
  assert.deepEqual(homeChanges.map(c => c.right.id).sort(),
    ["text", "docx", "pptx"].flatMap(type => ["createInRoot", "replaceInRoot"].map(key => "files." + type + "." + key)).sort());
  assert.deepEqual(workbookChanges.map(c => c.right.id), ["excel.comments.create", "excel.worksheets.add"]);
  const actions = [...homeChanges, ...workbookChanges];
  const candidate = compileSelection({ reads: sources, changes: actions });
  assert.throws(() => compileSelection({ reads: sources, changes: [], programReads: [driveRootGet] }));
  const { execute, discover, calls } = await connection(t, candidate, ids);
  for (const change of actions) {
    const { id, revision, scopes } = change.right;
    assert.deepEqual(scopes, ["Files.ReadWrite"]);
    if (homeChanges.includes(change)) assert.equal(revision, id.endsWith(".replaceInRoot") ? "6" : "5");
    for (const required of [...change.requiresRights, ...change.right.requiresAny.flat()]) {
      const rest = sources.filter(source => source.right.id !== required);
      if (rest.length < sources.length) assert.throws(() => compileSelection({ reads: rest, changes: [change] }), /unreachable/);
    }
    assert.equal(await discover({ op: id }), "unavailable");
    assert.equal(await execute({ op: id, args: {}, intentId: newIntentId() }), "unavailable");
  }
  for (const language of ["en", "es", "ja"]) {
    const html = renderChoices({}, candidate.rights, { language, selected: ids, pending: [] });
    const inputs = html.match(/<input\b[^>]*>/g);
    const root = candidate.rights.find(r => r.id === driveRootGet.right.id);
    assert.ok(root.readChoice.separate);
    assert.match(describeChoice(root, language).description, /protected reference|referencia protegida|保護された参照/);
    for (const change of actions) {
      const { id } = change.right;
      const row = candidate.rights.find(r => r.id === id);
      const input = inputs.find(markup => markup.includes(`name="right" value="${id}"`));
      assert.match(input, /data-access="individual"/);
      assert.doesNotMatch(input, /\schecked(?=[\s=/>])/i);
      const { description } = describeChoice(row, language);
      assert.ok(html.includes(description), id);
      if (id.startsWith("excel.")) {
        assert.match(description, /\.xlsx/);
        assert.match(description, /no version condition|sin condición de versión|バージョンの条件を付けません/);
      }
      if (id === "excel.comments.create") assert.match(description, /notify|notificaciones|通知/);
      else if (id === "excel.worksheets.add") assert.match(description, /automation|automatizaciones|自動処理/);
      else assert.match(description, /OneDrive/);
    }
  }
  assert.deepEqual(calls, []);
});

test("wide policy alone cannot expose a staged read, change or programmability", async t => {
  const { tools, execute, discover, calls } = await connection(t, undefined, ["mail.read"]);
  assert.ok(!("intentId" in tools[2].inputSchema.properties));
  assert.ok(!(await discover({ op: lists })).includes(lists));
  assert.equal(await execute({ op: lists, args: {} }), "unavailable");
  assert.equal(await execute({ op: folder, args: {}, intentId: newIntentId() }), "unavailable");
  assert.deepEqual(calls, []);
});

test("ten workloads fit consent and MCP framing, with authority preserved through every stage", async t => {
  const { summary, discover, execute, approve, calls } = await connection(t, staged, all);
  assert.equal(await discover({ op: "files.textDownload" }), "unavailable");
  assert.equal(await execute({ op: "files.textDownload", args: {} }), "unavailable");
  const cursor = /cursor ([\w-]+)/.exec(summary)?.[1];
  assert.ok(cursor && (await discover({ cursor })).startsWith("rev "));
  for (const { operation } of [...reads, ...changes]) {
    assert.ok((await discover({ op: operation.op })).includes(operation.op), operation.op);
  }
  assert.match(await execute({ op: lists, rev: "old", args: {} }), /Stale revision/);
  const request = { op: folder, args: { displayName: "Travel" }, intentId: newIntentId() };
  assert.equal(await execute(request, true), "unavailable");
  assert.deepEqual(calls, []);
  const page = JSON.parse(await execute({ op: lists, args: {} }));
  const todoListId = page.items[0].id;
  assert.match(todoListId, /^ref_/);
  assert.equal(await execute({ op: tasks, args: { todoListId: "ListA=" } }), "invalid_arguments");
  assert.deepEqual(JSON.parse(await execute({ op: tasks, args: { todoListId } })).items, []);
  const preview = JSON.parse(await execute(request));
  assert.equal(preview.status, "Proposed");
  assert.deepEqual(calls, ["GET /v1.0/me/todo/lists", "GET /v1.0/me/todo/lists/ListA%3D/tasks"]);
  assert.match(await (await approve(preview.approvalUrl)).text(), /Completed/);
  assert.equal(JSON.parse(await execute(request)).status, "Completed");
  assert.equal(calls.length, 3);
  assert.equal(calls[2], "POST /v1.0/me/mailFolders");
});

test("shared provider scopes cannot substitute for local actions or protected producers", async t => {
  const { execute, tools, calls } = await connection(t, staged, [lists]);
  assert.ok(!("intentId" in tools[2].inputSchema.properties));
  assert.equal(await execute({ op: tasks, args: {} }), "unavailable");
  assert.equal(await execute({ op: folder, args: {}, intentId: newIntentId() }), "unavailable");
  assert.deepEqual(calls, []);
});

test("the release keeps group, profile and organizer reads separate under an approved scope union", async t => {
  const selected = ["mail.groups.memberships", "people.directory.member", "people.profile.addresses",
    "meetings.webinars.organizer", "tasks.planner.personalActivity"];
  const unselected = ["mail.groups.conversations", "tasks.planner.membershipPlans", "people.shared.folder",
    "people.colleague.photo", "calendar.shared.lookup", "calendar.shared.events", "people.profile.addresses.visibility",
    "people.profile.anniversaries", "meetings.webinars.coOrganizer", "meetings.townhalls.organizer"];
  const { discover, execute, calls } = await connection(t, release, selected);
  for (const op of [...selected, ...unselected]) {
    assert.equal(release.rights.find(right => right.id === op)?.readChoice.separate, true, op);
    assert.ok(!release.programReads.some(read => read.right.id === op), op);
    const detail = await discover({ op });
    if (selected.includes(op)) assert.ok(detail.includes(op), op);
    else {
      assert.equal(detail, "unavailable", op);
      assert.equal(await execute({ op, args: {} }), "unavailable", op);
    }
  }
  assert.deepEqual(calls, []);
});

const search = "search.permitted";
const args = { query: "travel", limit: 3, sources: [{ op: lists }] };

test("search is opt-in and never adds a grant, even with compatible reads available", async t => {
  const { discover, execute, calls } = await connection(t, staged, [lists]);
  assert.equal(await discover({ op: search }), "unavailable");
  assert.equal(await execute({ op: search, args }), "unavailable");
  assert.deepEqual(calls, []);
});

test("native search keeps message identity opaque through MCP and permits the intended detail read", async t => {
  const { discover, execute, calls } = await connection(t, release, ["mail.read"]);
  const detail = await discover({ op: search });
  assert.match(detail, /mail\.search:native:subject/);
  assert.doesNotMatch(detail, /mail\.(?:notes|attachments|messages\.targets)/);
  const result = JSON.parse(await execute({ op: search, args: { ...args, sources: [{ op: "mail.search" }] } }, true));
  assert.equal(result.complete, true);
  assert.deepEqual(result.items.map(i => [i.op, i.title]), [["mail.search", "Travel"]]);
  assert.doesNotMatch(JSON.stringify(result), /PrivateMessage|PrivateConversation|message detail/);
  const id = result.items[0].id;
  assert.match(id, /^ref_/);
  assert.equal(await execute({ op: "mail.get", args: { id: "PrivateMessage" } }), "invalid_arguments");
  const message = JSON.parse(await execute({ op: "mail.get", args: { id } }, true));
  assert.equal(message.items[0].body, "message detail");
  assert.doesNotMatch(JSON.stringify(message), /PrivateMessage|PrivateConversation/);
  assert.deepEqual(calls, ["GET /v1.0/me/messages", "GET /v1.0/me/messages/PrivateMessage"]);
});

test("search lists and scans only selected Outlook metadata, including protected note IDs", async t => {
  const notes = "mail.notes.list";
  const categories = "mail.categories.list";
  const { discover, execute, calls } = await connection(t, release, [notes, categories]);
  const hidden = /PrivateNote|PrivateCategory|Unrelated|private body|private color|mail\.(?:rules|search|notes\.get)|unknown/;
  const detail = await discover({ op: search });
  assert.ok(detail.includes(notes) && detail.includes(categories));
  assert.doesNotMatch(detail, hidden);
  const selected = [{ op: notes }, { op: categories }];
  for (const op of ["mail.rules.list", "unknown"]) {
    // Rules share the categories permission, yet the user chose only categories.
    assert.equal(await execute({ op: search, args: { ...args, sources: [{ op }] } }), "unavailable");
    const result = JSON.parse(await execute({ op: search, args: { ...args, sources: [...selected, { op }] } }, true));
    assert.equal(result.complete, false);
    assert.deepEqual(result.coverage.map(c => [c.op, c.status]), [[notes, "end"], [categories, "end"]]);
    assert.deepEqual(result.items.map(i => [i.op, i.title]), [[notes, "Travel"], [categories, "Travel plans"]]);
    for (const item of result.items) assert.match(item.id, /^ref_/);
    assert.doesNotMatch(JSON.stringify(result), hidden);
    assert.equal(await execute({ op: "mail.notes.get", args: { noteId: result.items[0].id } }), "unavailable");
  }
  assert.deepEqual(calls, Array(2).fill(["GET /v1.0/me/notes", "GET /v1.0/me/outlook/masterCategories"]).flat());
});

test("search is bound to registered and selected reads, with encrypted per-source continuations", async t => {
  const approved = compileSelection({
    reads: release.reads, changes: release.changes.map(entry => entry.change), removal: true,
  });
  assert.deepEqual(release.rights, approved.rights);
  assert.deepEqual(releaseScopes, approved.delegatedScopes);
  assert.ok(release.rights.every(r => staged.rights.some(candidate => candidate.id === r.id)));
  const { discover, execute, calls } = await connection(t, release, [lists]);
  const detail = await discover({ op: search });
  assert.ok(detail.includes(lists) && !detail.includes(tasks) && !detail.includes("mail.search"));
  assert.equal(await execute({ op: search, args, cursor: opaque() }), "invalid_arguments");
  assert.equal(await execute({ op: search, args: { ...args, sources: [{ op: tasks }] } }), "unavailable");
  assert.equal(await execute({ op: search, args, intentId: newIntentId() }), "unavailable");
  assert.deepEqual(calls, []);
  // Unknown and excluded sources contribute neither requests nor coverage.
  const mixed = { ...args, sources: [...args.sources, { op: "unknown" }, { op: tasks }] };
  const first = JSON.parse(await execute({ op: search, args: mixed }, true));
  assert.deepEqual(first.coverage.map(c => c.op), [lists]);
  assert.doesNotMatch(JSON.stringify(first), /unknown|tasks\.todo\.tasks/);
  assert.equal(first.items[0].title, "Travel");
  assert.equal(first.items[0].op, lists);
  assert.equal(first.complete, false);
  assert.equal(first.coverage[0].status, "more");
  const cursor = first.coverage[0].cursor;
  assert.match(cursor, /^[A-Za-z0-9_-]{43}$/);
  assert.doesNotMatch(JSON.stringify(first), /https:|skip|@odata|ListA/);
  assert.equal(await execute({ op: lists, args: { limit: 3 }, cursor }), "invalid_cursor");
  const next = { ...args, sources: [{ op: lists, cursor }] };
  const changed = JSON.parse(await execute({ op: search, args: { ...next, query: "different" } }));
  assert.equal(changed.coverage[0].error, "invalid_cursor");
  assert.equal(calls.length, 1);
  const final = JSON.parse(await execute({ op: search, args: next }));
  assert.equal(final.complete, true);
  assert.equal(final.coverage[0].continued, true);
  assert.deepEqual(calls, ["GET /v1.0/me/todo/lists", "GET /v1.0/me/todo/lists"]);
  const incomplete = JSON.parse(await execute({ op: search, args: { ...next, sources: [...next.sources, { op: "unknown" }] } }));
  assert.equal(incomplete.complete, false);
  assert.equal(incomplete.coverage[0].status, "end");
  assert.doesNotMatch(JSON.stringify(incomplete), /unknown/);
});

test("program topic choices require selected operations and describe the effective intersection", async t => {
  const topic = "tasks.todo.programs";
  const program = release.programRights.find(right => right.id === topic);
  const list = release.rights.find(right => right.id === lists);
  const more = release.rights.find(right => right.id === tasks);
  const choices = [list, more, program];
  assert.ok(program && list && more);
  assert.deepEqual(program.scopes, []);
  assert.throws(() => compileSelection({ reads: [], changes: [], programReads: release.programReads }));
  assert.throws(() => compileSelection({ reads, changes: [], programReads: [reads.find(c => c.right.id === "excel.functions.abs")] }));
  for (const locale of ["en", "es", "ja"]) {
    const html = renderChoices({}, choices, { language: locale, selected: [lists], pending: [] });
    assert.ok(html.includes('data-access="individual"') && html.includes('value="tasks.todo.programs"'));
    assert.ok(!html.includes('value="tasks.todo.programs" checked'));
    assert.equal(review(choices, [program, list], locale).changes, undefined);
    const scope = groupChoice(program, locale);
    assert.equal(scope.service, groupChoice(list, locale).service);
    assert.ok(describeChoice(program, locale).label.includes(scope.service));
  }
  const f = fixture(t);
  t.after(() => f.db.db.close());
  Object.assign(f.options, { rights: choices, renderChoices, describeChoice, groupChoice, review });
  Object.assign(f.tenant, { rights: choices.map(r => r.id), reviewed: list.scopes, approved: list.scopes });
  f.restart();
  const page = await f.review([topic]);
  const body = await page.clone().text();
  assert.ok(body.includes('data-stage="choices"') && body.includes('role="alert"') && !body.includes('value="tasks.todo.lists" checked'));
  const next = await f.consent(page, [topic, lists]);
  const first = await next.text();
  assert.ok(first.includes('data-stage="review"') && first.includes('class="service-group"'));
  const firstReads = first.split('class="coverage"')[1].split("</div>")[0];
  assert.ok(firstReads.includes(list.label) && !firstReads.includes(more.label));
  assert.equal(first.split("Removing access here leaves Microsoft consent in place.").length, 2);
  const current = await f.connect([topic, lists]);
  const replace = await f.choices(current.access_token);
  const changed = await f.consent(replace, [topic, lists, tasks]);
  const kept = (await changed.text()).split('data-review="keep"')[1].split("</section>")[0];
  const readsNow = kept.split('class="coverage"')[1].split("</div>")[0];
  assert.ok(readsNow.includes(list.label) && readsNow.includes(more.label));
  assert.match(readsNow, /<em>/);
});

test("Files sharing requires an owner listing and an independent check before the roles read", async t => {
  const list = "files.drives.list", root = "files.drive.root.children.list";
  const status = "files.sharing.status", roles = "files.sharing.roles";
  const drive = { id: "b!fixture", name: "Work", driveType: "business", owner: { user: { id: oid } } };
  const parent = { id: "Root", driveId: drive.id, path: "/drives/b!fixture/root:", siteId: crypto.randomUUID() };
  const item = { id: "PrivateItem", name: "Sample", size: 12, eTag: "PrivateVersion", shared: { owner: drive.owner },
    parentReference: parent, sharepointIds: { tenantId: tid, siteId: parent.siteId, webId: crypto.randomUUID(), listId: crypto.randomUUID() } };
  const itemPath = "/v1.0/drives/b!fixture/items/PrivateItem";
  const rolePath = "/beta/drives/b!fixture/items/PrivateItem/permissions";
  const graph = (path, params) => {
    if (path === "/v1.0/me/drives") return Response.json({ value: [drive] });
    if (path === "/v1.0/drives/b!fixture/root/children") return Response.json({ value: [item] });
    if (path === itemPath) return Response.json(item);
    assert.equal(path, rolePath);
    assert.equal(params.get("$select"), "roles");
    return Response.json({ value: [{ roles: ["read"], grantedToV2: drive.owner, link: { webUrl: "PrivateLink" } }] });
  };
  const { execute, calls } = await connection(t, release, [list, root, status, roles], graph);
  const read = async (op, args) => JSON.parse(await execute({ op, args }, true)).items[0];
  const driveId = (await read(list, {})).id;
  const driveItemId = (await read(root, { driveId })).id;
  const args = { driveId, driveItemId };
  assert.equal(await execute({ op: roles, args }), "invalid_arguments");
  assert.equal(await execute({ op: "files.drive.item.get", args }), "unavailable");
  assert.equal(calls.length, 2);
  const checked = await read(status, args);
  assert.deepEqual(checked, { id: checked.id, sharedIndicator: true });
  assert.match(checked.id, /^ref_/);
  assert.notEqual(checked.id, driveItemId);
  assert.deepEqual(await read(roles, { driveId, driveItemId: checked.id }), { roles: ["read"] });
  assert.deepEqual(calls.slice(2), [itemPath, itemPath, rolePath, itemPath].map(path => "GET " + path));
});

test("Tasks.ReadWrite list changes are separate read-only paths with non-transferable cursors", async t => {
  const direct = "tasks.todo.listDelta";
  const self = "tasks.todo.self.listDelta";
  const roots = ["/v1.0/me/todo/lists/delta", "/v1.0/users/" + oid + "/todo/lists/delta"];
  const { execute, calls } = await connection(t, release, [direct, self], (path, params) => {
    assert.ok(roots.includes(path));
    const next = params.has("$skiptoken") || params.has("$deltatoken");
    const row = { id: "PrivateList", displayName: "Travel", isShared: true, isOwner: false };
    return Response.json({
      value: next ? [] : [row],
      [next ? "@odata.deltaLink" : "@odata.nextLink"]: "https://graph.microsoft.com" + path + (next ? "?$deltatoken=round" : "?$skiptoken=page"),
    });
  });
  for (const [op, other, path] of [[direct, self, roots[0]], [self, direct, roots[1]]]) {
    const before = calls.length;
    assert.equal(await execute({ op, args: { userId: oid } }, true), "invalid_arguments");
    assert.equal(await execute({ op: "tasks.todo.createList", args: {}, intentId: newIntentId() }), "unavailable");
    const first = JSON.parse(await execute({ op, args: {} }, true));
    assert.equal(first.items[0].displayName, "Travel");
    assert.ok(first.cursor && !first.deltaCursor);
    const end = JSON.parse(await execute({ op, args: {}, cursor: first.cursor }, true));
    assert.ok(end.deltaCursor && !end.cursor);
    assert.doesNotMatch(JSON.stringify([first, end]), /PrivateList|deltatoken|skiptoken|microsoft\.com/);
    for (const cursor of [first.cursor, end.deltaCursor]) {
      assert.equal(await execute({ op: other, args: {}, cursor }, true), "invalid_cursor");
    }
    assert.deepEqual(JSON.parse(await execute({ op, args: {}, cursor: end.deltaCursor }, true)).items, []);
    assert.deepEqual(calls.slice(before), Array(3).fill("GET " + path));
  }
});

test("read-only meeting suggestions use only the authorized signed-in route and do not issue invitations", async t => {
  const self = "calendar.availability.selfSuggestions";
  const me = "calendar.availability.suggestions";
  const start = "2030-02-04T08:00:00", end = "2030-02-04T08:30:00";
  const address = "member@example.org";
  const args = { attendees: [address], startDateTime: start + "Z", endDateTime: "2030-02-04T10:00:00Z" };
  const expected = "/v1.0/users/" + oid + "/findMeetingTimes";
  const { calls, execute, discover } = await connection(t, release, [self], path => {
    assert.equal(path, expected);
    return Response.json({ meetingTimeSuggestions: [{
      confidence: 100, organizerAvailability: "free", suggestionReason: "Private", locations: ["Private"],
      meetingTimeSlot: { start: { dateTime: start, timeZone: "UTC" }, end: { dateTime: end, timeZone: "UTC" } },
      attendeeAvailability: [{ availability: "free", attendee: { emailAddress: { address } } }],
    }] });
  });
  assert.equal(await discover({ op: me }), "unavailable");
  assert.equal(await execute({ op: me, args }, true), "unavailable");
  assert.equal(await execute({ op: self, args: { ...args, userId: oid } }, true), "invalid_arguments");
  assert.equal(await execute({ op: "calendar.invite", args, intentId: newIntentId() }), "unavailable");
  assert.deepEqual(calls, []);
  const page = JSON.parse(await execute({ op: self, args }, true));
  assert.deepEqual(page.items, [{ meetingTimeSuggestions: [{ start: start + ".000Z", end: end + ".000Z" }] }]);
  assert.deepEqual(calls, ["POST " + expected]);
});

for (const [op, view] of [
  ["tasks.planner.moveBucket", ""], ["tasks.planner.moveInBucket", "/bucketTaskBoardFormat"],
  ["tasks.planner.moveInProgress", "/progressTaskBoardFormat"], ["tasks.planner.moveUnassigned", "/assignedToTaskBoardFormat"],
  ["tasks.planner.checkStep", "/details"],
]) {
  test(op + " uses only the selected producer, reviews both versions and records a lost PATCH across restart", async t => {
    const column = !view, step = view === "/details";
    const ids = column ? ["tasks.planner.plans", "tasks.planner.buckets"] : ["tasks.planner.assigned"];
    const planId = "P".repeat(28);
    const key = "00000000-0000-4000-8000-000000000001";
    const target = "T".repeat(28), relative = "R".repeat(28);
    const item = (id, title) => ({ id, title, "@odata.etag": '"task"', planId,
      bucketId: "B".repeat(28), assignments: {}, percentComplete: 50, dueDateTime: null });
    const field = op.endsWith("Unassigned") ? "unassignedOrderHint" : "orderHint";
    const first = item(target, "Prepare"), second = item(relative, "Submit");
    const format = (task, hint) => ({ id: task.id, "@odata.etag": 'W/"format"', orderHintsByAssignee: {},
      ...(column && { name: task.title, planId }), ...(step ? { checklist: { [key]: { title: "Measure", isChecked: false } } } : { [field]: hint }) });
    const before = format(first, "recent"), anchor = format(second, "middle");
    const root = "/v1.0/planner/" + (column ? "buckets/" : "tasks/");
    const writes = [];
    const { execute, discover, calls, approve, restart } = await connection(t, release, [...ids, op], (path, _, wire) => {
      if (wire.method === "PATCH") {
        writes.push(wire);
        throw Error("lost response");
      }
      if (path.endsWith("/me/planner/tasks")) return Response.json({ value: [first, second] });
      if (path.endsWith("/me/planner/plans")) return Response.json({ value: [{ id: planId, title: "Launch", createdDateTime: null }] });
      if (path.endsWith("/plans/" + planId + "/buckets")) return Response.json({ value: [before, anchor] });
      if (path === root + target + view) return Response.json(before);
      if (path === root + relative + view) return Response.json(anchor);
      if (path === root + target) return Response.json(first);
      if (path === root + relative) return Response.json(second);
      assert.fail("unexpected Planner request");
    });
    assert.deepEqual(calls, []);
    const selected = release.rights.find(r => r.id === op);
    assert.equal(selected.requiresAny.length, 1);
    assert.ok((await discover({ op })).includes(op));
    const read = async (op, args = {}) => JSON.parse(await execute({ op, args }, true)).items;
    const items = column ? await read(ids[1], { plannerPlanId: (await read(ids[0]))[0].id }) : await read(ids[0]);
    const args = { [column ? "plannerBucketId" : "plannerTaskId"]: items[0].id,
      ...(step ? { stepTitle: "Measure", isChecked: true } : { anchorId: items[1].id, position: "before" }) };
    const proposal = () => ({ op, args, intentId: newIntentId() });
    if (!step) {
      const denied = await execute({ ...proposal(), args: { ...args, anchorId: items[0].id } });
      assert.doesNotMatch(denied, /approvalUrl/);
    }
    assert.equal(await execute(proposal(), true), "unavailable");
    const stale = JSON.parse(await execute(proposal()));
    (step ? before : anchor)["@odata.etag"] = '"changed"';
    await approve(stale.approvalUrl, html => assert.match(html, /Prepare/));
    assert.equal(writes.length, 0);
    const request = proposal();
    const pending = JSON.parse(await execute(request));
    assert.equal(pending.status, "Proposed");
    assert.equal(writes.length, 0);
    const language = column ? "es" : step ? "ja" : "en";
    await approve(pending.approvalUrl, html => {
      assert.match(html, step ? /Prepare.*Measure.*オフ.*オン/s : /Prepare.*Submit/s);
      assert.match(html, /notificaciones|通知|notifications/);
      assert.doesNotMatch(html, /ref_|W\/|TTTTTTTT|RRRRRRRR|00000000-0000-4000-8000-000000000001/);
    }, language);
    restart();
    assert.equal(JSON.parse(await execute(request)).status, "Unknown");
    assert.equal(writes.length, 1);
    assert.equal(new URL(writes[0].url).pathname, root + target + view);
    assert.equal(writes[0].headers.get("If-Match"), before["@odata.etag"]);
    assert.deepEqual(await writes[0].json(), step ?
      { checklist: { [key]: { "@odata.type": "microsoft.graph.plannerChecklistItem", isChecked: true } } } : { [field]: " middle!" });
  });
}
