import assert from "node:assert/strict";
import test from "node:test";
import { fixture } from "@m365mcp/broker/test/flow.mjs";
import { extraReads } from "@m365mcp/graph/src/registry.ts";
import { rights } from "@m365mcp/graph/src/catalog.ts";
import { choiceAssets, describeChoice, renderChoices, review } from "../src/consent.ts";
import { readChoices } from "../src/read-choices.ts";

const registered = readChoices(extraReads);
const byId = new Map(registered.map(r => [r.id, r]));
const pick = (...ids) => ids.map(id => {
  const right = byId.get(id);
  assert.ok(right, id);
  return right;
});
const context = { language: "en", selected: [], pending: [] };
const select = (choices, options) => renderChoices({}, choices, { ...context, ...options });

function configure(t, catalog, eligible = catalog, pending = []) {
  const f = fixture(t);
  t.after(() => f.db.db.close());
  const scopes = [...new Set(catalog.flatMap(r => r.scopes))];
  Object.assign(f.options, { rights: catalog, renderChoices, choiceAssets, describeChoice, review });
  Object.assign(f.tenant, { rights: eligible.map(r => r.id), reviewed: scopes, approved: scopes.filter(s => !pending.includes(s)) });
  f.restart();
  return f;
}

test("all registered reads retain exact authority and localized labels without enabling them", () => {
  assert.equal(registered.length, extraReads.length);
  assert.equal(readChoices([]).length, 0);
  assert.throws(() => readChoices([extraReads[0], extraReads[0]]), /ambiguous/);
  assert.throws(() => readChoices([{ ...extraReads[0] }]), /Uncompiled/);
  for (const { right, operation, references } of extraReads) {
    const { readChoice, ...authority } = byId.get(right.id);
    assert.deepEqual(authority, right);
    assert.equal(readChoice.topic, operation.topic);
    assert.deepEqual(right.requiresAny ?? [], Object.values(references?.consumes ?? {}).map(rule => rule.from));
    for (const language of ["en", "es", "ja"]) {
      const row = describeChoice(byId.get(right.id), language);
      assert.equal(row.label, operation.label[language]);
      assert.ok(row.description.trim().length > 0);
    }
  }
  const html = select([...rights, ...registered]);
  assert.equal(html.match(/name="right"/g)?.length, rights.length + registered.length);
  assert.equal(html.match(/data-access="read"/g)?.length, registered.filter(r => !r.readChoice.separate).length + 1);
  assert.ok(html.includes('data-access="individual" name="right" value="mail.send"'));
  assert.ok(!html.includes(" checked"));
  assert.ok(!select(rights).includes('value="teams.joined"'));
});

test("approved alternatives stay explicit and hidden roots cannot appear in instructions", () => {
  const roots = pick("tasks.planner.assigned", "tasks.planner.myDay");
  const task = pick("tasks.planner.task");
  const restricted = select([roots[0], ...task]);
  assert.ok(restricted.includes("Select first · My Planner assignments"));
  for (const hidden of pick("tasks.planner.myDay", "tasks.planner.planTasks", "tasks.planner.bucketTasks")) {
    assert.ok(!restricted.includes(hidden.id) && !restricted.includes(hidden.label));
  }
  assert.ok(select([...roots, ...task]).includes("My Planner assignments or Planner My Day"));
  assert.ok(!select(task).includes('name="right"'));
  assert.ok(!select(pick("files.drive.item.children.list", "files.drives.list")).includes('value="files.drive.item.children.list"'));
  const mixed = select(pick("tasks.todo.lists", "tasks.todo.tasks", "tasks.planner.assigned"), { language: "ja" });
  assert.ok(mixed.includes("先に選択") && mixed.includes("To Do のリストとタスク") && mixed.includes("Planner のプランとタスク"));
});

test("incomplete drafts stay editable, never grant a producer and never cross an admin gate", async t => {
  const path = pick("teams.joined", "teams.channels", "teams.posts", "teams.replies");
  const f = configure(t, registered, path);
  const incomplete = await f.review(["teams.joined", "teams.posts", "teams.replies"]);
  assert.equal(incomplete.status, 200);
  const html = await incomplete.clone().text();
  assert.ok(html.includes('data-stage="choices"') && html.includes('role="alert"'));
  assert.ok(html.includes('value="teams.posts" checked') && !html.includes('value="teams.channels" checked'));
  assert.ok(!html.includes("teams.primaryChannel"));
  const complete = await f.consent(incomplete, path.map(r => r.id));
  assert.ok((await complete.text()).includes('data-stage="review"'));
  f.tenant.approved = f.tenant.approved.filter(s => !path[1].scopes.includes(s));
  f.restart();
  const pending = await f.choices();
  const page = await pending.clone().text();
  assert.ok(page.includes("administrator approval"));
  assert.ok(!page.includes('value="teams.posts"') && !page.includes('value="teams.channels"'));
  assert.equal((await f.consent(pending, path.map(r => r.id))).status, 400);
});

test("large selection travels as right IDs alone within the broker form limit", async t => {
  const synthetic = Array.from({ length: 1000 }, (_, i) => ({
    ...rights[0], id: "tasks.todo.synthetic.read." + i, label: "Example read " + i,
  }));
  const catalog = [...registered, ...synthetic];
  const f = configure(t, catalog);
  const selected = catalog.map(r => r.id);
  const body = new URLSearchParams([["csrf", "x".repeat(43)], ["decision", "allow"], ...selected.map(id => ["right", id])]);
  assert.ok(Buffer.byteLength(body.toString()) < 65536);
  const result = await f.review(selected);
  assert.equal(result.status, 200);
  const html = await result.text();
  assert.ok(html.includes('data-stage="review"') && html.includes("Example read 999"));
});

test("organization-wide permissions require separate consent even beside ordinary profile reads", async t => {
  const separate = pick("people.reporting.manager", "people.reporting.directReports");
  const catalog = [...pick("people.profile.photo"), ...separate];
  const f = configure(t, catalog);
  for (const [language, broader] of [["en", "broader permissions"], ["es", "permisos más amplios"], ["ja", "広範な権限"]]) {
    const choices = select(catalog, { language });
    for (const right of separate) {
      assert.ok(choices.includes(`data-access="individual" name="right" value="${right.id}"`));
    }
    assert.ok(!choices.includes(" checked"));
    assert.ok(choices.includes(broader));
    assert.notEqual(describeChoice(separate[0], language).description, describeChoice(separate[1], language).description);
    const only = review([catalog[0]], [], language);
    assert.ok(!only.disclosure.includes(broader));
    const page = await f.consent(await f.choices(), [separate[0].id], "allow", { "Accept-Language": language });
    const html = await page.text();
    assert.ok(html.includes(review([separate[0]], [], language).disclosure));
    assert.ok(html.includes(describeChoice(separate[0], language).description));
    assert.ok(!html.includes(describeChoice(separate[1], language).label));
  }
  const grant = await f.connect([separate[0].id]);
  const { rights } = await (await f.call(grant.access_token)).json();
  assert.deepEqual(rights, [separate[0].id]);
});
