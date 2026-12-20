import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { defineChange } from "../../src/change.ts";
import { changes } from "../../src/changes/sharepoint.ts";
import { effectRegistry } from "../../src/effect-registry.ts";
import { reads } from "../../src/reads/sharepoint.ts";
import { MailReader, type GraphGrant } from "../../src/transport.ts";

const tenantId = "aaaaaaaa-1234-1234-1234-123456789012";
const siteId = "bbbbbbbb-1234-1234-1234-123456789012";
const webId = "cccccccc-1234-1234-1234-123456789012";
const listId = "dddddddd-1234-1234-1234-123456789012";
const columnId = "eeeeeeee-1234-1234-1234-123456789012";
const site = "example.sharepoint.com," + siteId + "," + webId;
const sharepointIds = { tenantId, siteId, webId, listId };
const column = { id: columnId, name: "Title", displayName: "Title", readOnly: false, hidden: false,
  text: { allowMultipleLines: false, appendChangesToExistingText: false, maxLength: 255 } };
const list = { id: listId, name: "Projects", list: { template: "genericList", hidden: false },
  sharepointIds, columns: [column, { name: "Body", defaultValue: "PRIVATE" }] };
const eTag = '"{12345678-1234-1234-1234-123456789012},42"';
const current = { id: "42", sharepointIds: { ...sharepointIds, listItemId: "42" },
  fields: { Title: "First draft", Body: "PRIVATE" }, eTag, "@odata.etag": eTag };
const created = { id: "43", sharepointIds: { ...sharepointIds, listItemId: "43" },
  fields: { Title: "Final draft", Body: "PRIVATE" } };
const path = "https://graph.microsoft.com/v1.0/sites/" + encodeURIComponent(site) + "/lists/" + listId;
const op = "sharepoint.items.rename";
const prepare = effectRegistry(changes);

async function fixture(t: TestContext) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const records = new Map<string, string>();
  const reader = new MailReader(() => ({
    async get(_, key) { return records.get(key); },
    async put(_, value, _expiresAt, check) {
      check();
      const key = String(records.size).padStart(24, "0");
      records.set(key, value);
      return key;
    },
  }), { exec(query, ...params) { return db.prepare(query).all(...params); } }, reads);
  const grant: GraphGrant = {
    identity: { tid: tenantId, oid: "subject" }, clientId: "client", lineage: "line", generation: 1, revision: 1,
    rev: "revision", policyVersion: "policy", rights: [...reads, ...changes].map(entry => entry.right), recheck() {},
    dispatch(_, build) { return build("synthetic")(); },
  };
  const calls: Request[] = [];
  const responses: (() => Response)[] = [];
  t.mock.method(globalThis, "fetch", async (request: Request) => {
    calls.push(request);
    const reply = responses.shift();
    assert(reply, "unexpected request");
    return reply();
  });
  function json(data: unknown, headers?: HeadersInit) {
    responses.push(() => Response.json(data, { headers }));
  }
  json({ value: [{ id: site, displayName: "Project site", sharepointIds }] });
  const parent = { siteId: (await reader.read(grant, "sharepoint.sites.followed", {})).items[0]?.id };
  json({ value: [list, { ...list, id: columnId }] });
  const lists = await reader.read(grant, "sharepoint.lists.list", parent);
  const target = { ...parent, listId: lists.items[0]?.id };
  json({ value: [current] });
  const items = await reader.read(grant, "sharepoint.items.list", target);
  const input = { ...target, itemId: items.items[0]?.id, title: "Final draft" };
  const plan = () => prepare(grant, op, input, reader);
  const before = calls.length;
  function ready() {
    json(list);
    json(current, { ETag: eTag });
    return plan();
  }
  return { input, reader, grant, plan, ready, json, responses, calls, before, other: lists.items[1]?.id };
}

test("only a reviewed title and exact strong item version can reach the fields endpoint", async t => {
  const f = await fixture(t);
  const plan = f.ready();
  const review = await plan.review();
  assert.match(review.target ?? "", /^[\w-]{43}$/);
  assert((review.expiresAt ?? 0) > Date.now());
  assert.deepEqual(review.fields.map(field => field.value), [site, "Projects", listId, "42", '"First draft"', '"Final draft"']);
  assert.doesNotMatch(JSON.stringify(review), /PRIVATE/);
  const lookups = f.calls.slice(f.before);
  assert.equal(lookups.length, 2);
  for (const [index, wire] of lookups.entries()) {
    assert.equal(wire.method, "GET");
    assert.equal(wire.redirect, "manual");
    const url = new URL(wire.url);
    assert.equal(url.origin + url.pathname, path + (index ? "/items/42" : ""));
    assert.deepEqual([...url.searchParams], index ? [
      ["$select", "id,eTag,sharepointIds"], ["$expand", "fields(select=Title)"],
    ] : [
      ["$select", "id,name,list,system,sharepointIds"], ["$expand", "columns(select=id,name,displayName,readOnly,hidden,text)"],
    ]);
  }
  f.json({ Title: "Final draft", Body: "PRIVATE" });
  const start = plan.prepare(review, "synthetic");
  assert.deepEqual(await start(), { status: "Completed" });
  const wire = f.calls.at(-1);
  assert(wire);
  assert.equal(wire.method, "PATCH");
  assert.equal(wire.redirect, "manual");
  assert.equal(wire.url, path + "/items/42/fields");
  assert.equal(wire.headers.get("If-Match"), eTag);
  assert.equal(await wire.text(), '{"Title":"Final draft"}');
  assert.throws(() => plan.prepare(review, "synthetic"));
  await assert.rejects(start());
  assert.equal(f.calls.length, f.before + 3);
});

test("a rename accepts matching optional identity and a consistent new version", async t => {
  const f = await fixture(t);
  const plan = f.ready();
  const review = await plan.review();
  const changed = '"new-version"';
  f.json({ "@odata.type": "#microsoft.graph.fieldValueSet", Title: f.input.title, id: current.id,
    sharepointIds: current.sharepointIds, parentReference: { siteId: site }, value: "custom column",
    "@odata.etag": changed, eTag: changed }, { ETag: changed });
  const start = plan.prepare(review, "synthetic");
  assert.deepEqual(await start(), { status: "Completed" });
  await assert.rejects(start());
  assert.deepEqual(f.calls.slice(f.before).map(call => call.method), ["GET", "GET", "PATCH"]);
});

test("a contradictory rename receipt stays Unknown and never repeats the approved PATCH", async t => {
  const f = await fixture(t);
  const changed = '"new-version"';
  const title = f.input.title;
  const invalid = [
    { id: "43" }, { id: null }, { ID: "43" }, { listItemId: "43" },
    { title: "Other" }, { TITLE: title }, { Title: null },
    { "@odata.etag": eTag }, { eTag }, { ETag: eTag }, { "@odata.etag": null },
    { "@odata.etag": changed, eTag: '"another"' }, { eTag: 'W/"weak"' },
    { deleted: {} }, { "@removed": {} }, { "@odata.type": "#microsoft.graph.listItem" },
    { value: [] }, { fields: { Title: "Other" } }, { "@odata.deltaLink": "PRIVATE" }, { "@odata.nextLink": "PRIVATE" },
    { parentReference: { siteId: site.replace("example", "other") } },
    { parentReference: { sharepointIds: { ...sharepointIds, listId: columnId } } },
    ...Object.keys(current.sharepointIds).map(key =>
      ({ sharepointIds: { ...current.sharepointIds, [key]: key === "listItemId" ? "43" : columnId } })),
  ];
  for (const reply of [
    ...invalid.map(extra => () => Response.json({ Title: title, ...extra })),
    () => Response.json({ Title: title }, { headers: { ETag: eTag } }),
    () => Response.json({ Title: title, "@odata.etag": changed }, { headers: { ETag: '"another"' } }),
    () => new Response('{"Title":"Other","Title":"Final draft"}', { headers: { "Content-Type": "application/json" } }),
  ]) {
    const plan = f.ready();
    const review = await plan.review();
    const before = f.calls.length;
    f.responses.push(reply);
    const start = plan.prepare(review, "synthetic");
    assert.deepEqual(await start(), { status: "Unknown" });
    await assert.rejects(start());
    assert.throws(() => plan.prepare(review, "synthetic"));
    assert.deepEqual(f.calls.slice(before).map(call => call.method), ["PATCH"]);
    assert.equal(f.calls.at(-1)?.headers.get("If-Match"), eTag);
  }
});

test("a conflicting edit is terminal and an ambiguous response is never replayed", async t => {
  const f = await fixture(t);
  for (const [respond, outcome] of [
    [() => new Response(null, { status: 412 }), { status: "Rejected", conflict: true }],
    [() => new Response(null, { status: 403 }), { status: "Rejected" }],
    [() => { throw new Error("dropped"); }, { status: "Unknown" }],
    [() => Response.json({ Title: "Different title" }), { status: "Unknown" }],
    [() => new Response(null, { status: 302, headers: { Location: "https://example.invalid/" } }), { status: "Unknown" }],
  ] as const) {
    const plan = f.ready();
    const review = await plan.review();
    const before = f.calls.length;
    f.responses.push(respond);
    const start = plan.prepare(review, "synthetic");
    assert.deepEqual(await start(), outcome);
    await assert.rejects(start());
    assert.equal(f.calls.length, before + 1);
    assert.equal(f.calls.at(-1)?.headers.get("If-Match"), eTag);
  }
});

test("approval is invalid after revision drift or revocation of a producer", async t => {
  const f = await fixture(t);
  const plan = f.ready();
  const original = await plan.review();
  f.json(list);
  f.json({ ...current, eTag: '"43"', "@odata.etag": '"43"' });
  const changed = await plan.review();
  assert.equal(original.target, changed.target);
  assert.notDeepEqual(original.preconditions, changed.preconditions);
  assert.throws(() => plan.prepare(original, "synthetic"));
  const next = f.ready();
  const approval = await next.review();
  const start = next.prepare(approval, "synthetic");
  f.grant.rights = f.grant.rights.filter(r => r.id !== "sharepoint.sites.followed");
  await assert.rejects(start());
  assert(f.calls.every(call => call.method === "GET"));
});

test("forbid dynamic fields, links, content, wildcard tags and cross-list references", async t => {
  const f = await fixture(t);
  for (const change of [
    { fields: { Title: "Other" } }, { Body: "HTML" }, { eTag: "*" }, { method: "POST" }, { siteId: site },
    { listId }, { itemId: "42" }, { title: "title\nextra" }, { title: "https://example.invalid" },
    { title: "<script>" }, { title: "=HYPERLINK()" }, { title: "title\u202Ehidden" }, { title: "x".repeat(256) },
    { share: true }, { recipients: [] }, { account: "other" },
  ]) {
    assert.throws(() => prepare(f.grant, op, { ...f.input, ...change }, f.reader), { code: "invalid_arguments" });
  }
  const mismatched = prepare(f.grant, op, { ...f.input, listId: f.other }, f.reader);
  await assert.rejects(mismatched.review(), { code: "invalid_arguments" });
  f.grant.rights = f.grant.rights.filter(r => r.id !== op);
  assert.throws(f.plan, { code: "unavailable" });
  assert.equal(f.calls.length, f.before);
});

test("preflight rejects libraries, hidden lists, invalid schema, stale identity or ambiguous tags", async t => {
  const f = await fixture(t);
  for (const invalid of [
    { list: { template: "documentLibrary", hidden: false } }, { list: { ...list.list, hidden: true } }, { system: {} },
    { id: columnId }, { sharepointIds: { ...sharepointIds, tenantId: columnId } }, { columns: [] },
    { columns: [column, column] }, { "columns@odata.nextLink": "PRIVATE" },
    ...[{ readOnly: true }, { hidden: true }, { displayName: "Other" }, { text: null },
      { text: { ...column.text, maxLength: 5 } }, { text: { ...column.text, allowMultipleLines: true } }]
      .map(change => ({ columns: [{ ...column, ...change }] })),
  ]) {
    f.json({ ...list, ...invalid });
    await assert.rejects(f.plan().review());
  }
  for (const invalid of [
    { id: "43" }, { sharepointIds: { ...current.sharepointIds, webId: columnId } },
    { sharepointIds: { ...current.sharepointIds, listItemId: "43" } }, { fields: { Title: "Final draft" } },
    { fields: {} }, { "@odata.etag": '"other"' }, { "@odata.nextLink": "PRIVATE" },
    ...[undefined, "*", 'W/"weak"', '"one","two"', '"bad\r\nvalue"'].map(value => ({ eTag: value, "@odata.etag": value })),
  ]) {
    f.json(list);
    f.json({ ...current, ...invalid });
    await assert.rejects(f.plan().review());
  }
  f.json(list);
  f.json(current, { ETag: '"other"' });
  await assert.rejects(f.plan().review());
  assert(f.calls.every(call => call.method === "GET"));
});

test("the closed SharePoint descriptor accepts no injected authority and discloses broad permission", () => {
  const descriptor = { sharepointAction: "rename", path: "/sites" } as const;
  assert.throws(() => defineChange(descriptor));
  const change = changes[0];
  assert(change);
  assert.deepEqual(change.right.scopes, ["Sites.ReadWrite.All"]);
  assert.match(change.guidance.consequence, /all sites you can edit/);
  assert.match(change.guidance.consequence, /workflows/);
  assert.equal(change.requiresProof, true);
});

test("create one plain-title item on a verified list without exposing the created identifier", async t => {
  const f = await fixture(t);
  const { siteId, listId: listRef, title } = f.input;
  const input = { siteId, listId: listRef, title };
  const create = "sharepoint.items.create";
  const minimal = { ...f.grant, rights: f.grant.rights.filter(r => r.id !== op && r.id !== "sharepoint.items.list") };
  const plan = prepare(minimal, create, input, f.reader);
  f.json(list);
  const approval = await plan.review();
  assert.deepEqual(approval.fields.map(field => field.value), [site, "Projects", listId, '"Final draft"']);
  assert((approval.expiresAt ?? 0) > Date.now());
  assert.match(approval.target ?? "", /^[\w-]{43}$/);
  assert.equal(f.calls.length, f.before + 1);
  assert.equal(f.calls.at(-1)?.method, "GET");
  f.responses.push(() => Response.json(created, { status: 201 }));
  const start = plan.prepare(approval, "synthetic");
  assert.deepEqual(await start(), { status: "Completed" });
  const wire = f.calls.at(-1);
  assert(wire);
  assert.equal(wire.method, "POST");
  assert.equal(wire.redirect, "manual");
  assert.equal(wire.url, path + "/items");
  assert.equal(wire.headers.get("If-Match"), null);
  assert.equal(await wire.text(), '{"fields":{"Title":"Final draft"}}');
  await assert.rejects(start());
  assert.equal(f.calls.length, f.before + 2);
});

test("list creation review rejects additional fields, schema drift and unexpected response shapes", async t => {
  const f = await fixture(t);
  const { siteId, listId, title } = f.input;
  const args = { siteId, listId, title };
  const create = (input: object) => prepare(f.grant, "sharepoint.items.create", input, f.reader);
  for (const extra of [{ shared: true }, { fields: { Status: "closed" } }, { title: "<p>Text</p>" }, { itemId: f.input.itemId }]) {
    assert.throws(() => create({ ...args, ...extra }), { code: "invalid_arguments" });
  }
  f.json({ ...list, list: { template: "documentLibrary", hidden: false } });
  await assert.rejects(create(args).review());
  const plan = create(args);
  f.json(list);
  const previous = await plan.review();
  f.json({ ...list, columns: [{ ...column, text: { ...column.text, maxLength: 200 } }] });
  const changed = await plan.review();
  assert.notDeepEqual(previous.preconditions, changed.preconditions);
  assert.throws(() => plan.prepare(previous, "synthetic"));
  const retry = create(args);
  f.json(list);
  const approval = await retry.review();
  f.responses.push(() => Response.json({ id: "not-an-item" }, { status: 201 }));
  assert.deepEqual(await retry.prepare(approval, "synthetic")(), { status: "Unknown" });
  assert.equal(f.calls.filter(call => call.method === "POST").length, 1);
});

test("a matching typed receipt can include default fields and consistent parent evidence", async t => {
  const f = await fixture(t);
  const { siteId, listId } = f.input;
  const title = "最終案 2";
  const plan = prepare(f.grant, "sharepoint.items.create", { siteId, listId, title }, f.reader);
  f.json(list);
  const approval = await plan.review();
  f.responses.push(() => Response.json({
    ...created, "@odata.type": "#microsoft.graph.listItem",
    parentReference: { siteId: site, sharepointIds },
    sharepointIds: { ...created.sharepointIds, webId: webId.toUpperCase() },
    fields: { id: created.id, Title: title, Status: "Draft" },
  }, { status: 201 }));
  assert.deepEqual(await plan.prepare(approval, "synthetic")(), { status: "Completed" });
  assert.deepEqual(f.calls.slice(f.before).map(call => call.method), ["GET", "POST"]);
});

test("incomplete, contradictory or ambiguous creation receipts stay Unknown after exactly one POST", async t => {
  const f = await fixture(t);
  const { siteId, listId, title } = f.input;
  const invalid = [
    { id: "43" }, { ...created, fields: undefined }, { ...created, fields: { Title: null } },
    { ...created, fields: { Title: "Different" } }, { ...created, fields: { Title: title, title: "Other" } },
    { ...created, fields: { Title: title, id: "44" } }, { ...created, id: "44" },
    { ...created, id: "043", sharepointIds: { ...created.sharepointIds, listItemId: "043" } },
    { ...created, sharepointIds: undefined },
    ...Object.keys(created.sharepointIds).flatMap(key => [undefined, key === "listItemId" ? "44" : columnId]
      .map(value => ({ ...created, sharepointIds: { ...created.sharepointIds, [key]: value } }))),
    { ...created, parentReference: { siteId: site.replace("example", "other") } },
    { ...created, parentReference: { sharepointIds: { ...sharepointIds, listId: columnId } } },
    { ...created, "@odata.type": "#microsoft.graph.driveItem" },
    { ...created, deleted: {} }, { ...created, "@removed": { reason: "deleted" } },
    { ...created, value: [created] }, { ...created, "@odata.nextLink": "PRIVATE" },
    { ...created, "fields@odata.nextLink": "PRIVATE" }, { ...created, "@odata.deltaLink": "PRIVATE" },
  ];
  for (const reply of [
    ...invalid.map(row => () => Response.json(row, { status: 201 })),
    () => new Response(JSON.stringify(created).replace('"id":"43"', '"id":"44","id":"43"'),
      { status: 201, headers: { "Content-Type": "application/json" } }),
    () => new Response(null, { status: 201 }),
    () => Response.json(created, { status: 200 }),
    () => { throw new Error("response dropped"); },
  ]) {
    const plan = prepare(f.grant, "sharepoint.items.create", { siteId, listId, title }, f.reader);
    f.json(list);
    const approval = await plan.review();
    const before = f.calls.length;
    f.responses.push(reply);
    const send = plan.prepare(approval, "synthetic");
    assert.deepEqual(await send(), { status: "Unknown" });
    await assert.rejects(send());
    assert.throws(() => plan.prepare(approval, "synthetic"));
    assert.deepEqual(f.calls.slice(before).map(call => call.method), ["POST"]);
  }
});
