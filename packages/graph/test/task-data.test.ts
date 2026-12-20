import assert from "node:assert/strict";
import test from "node:test";
import { projection } from "../src/projection.ts";
import { taskDeltaLink, taskFields, taskRow, type TaskData } from "../src/task-data.ts";

function project(kind: TaskData, row: unknown) {
  return projection(taskFields(kind)).project(taskRow(kind, row));
}

test("Planner open maps release labels and checks without keys, destinations or identities", () => {
  const step = { title: "Confirm", isChecked: false, lastModifiedBy: "SECRET" };
  const details = {
    description: "Read the plan", checklist: { "d280ed1a-9f6b-4f9c-a962-fb4d00dc50ff": step },
    references: { "https%3A//SECRET": { alias: "Memo", type: "Other", lastModifiedBy: "SECRET" } },
  };
  assert.deepEqual(project("details", details), {
    description: details.description, checklist: [{ title: "Confirm", isChecked: false }],
    references: [{ alias: "Memo", type: "Other" }],
  });
  assert.throws(() => project("details", { ...details, checklist: { key: step } }));
  assert.throws(() => project("details", { ...details, references: [] }));
  const references = Object.fromEntries(Array.from({ length: 101 }, (_, i) => ["https://example/" + i, {}]));
  assert.throws(() => project("details", { ...details, references }), { code: "too_large" });
});

test("Planner comments use bounded plain text and suppress deleted, unsupported or linked text", () => {
  const base = { messageType: "richTextHtml", createdDateTime: "2026-01-01", deletedTime: null, from: "SECRET" };
  const render = (content: string, other = {}) => project("comments", { ...base, content, ...other });
  assert.deepEqual(render('<p>Hello <a href="SECRET">Team</a> &amp; <b>friends</b></p>'), {
    messageType: base.messageType, createdDateTime: base.createdDateTime, deletedTime: null, text: "Hello Team & friends",
  });
  for (const content of ["<script>SECRET</script>", "<span hidden>SECRET</span>", "https:&#47;&#47;SECRET",
    "&lt;script&gt;SECRET", "h<b>ttp</b>s://SECRET"]) assert.equal(render(content).text, null);
  assert.equal(render("SECRET", { deletedTime: "2026-01-02" }).text, null);
  assert.equal(render("SECRET", { deletedDateTime: "2026-01-02" }).text, null);
  assert.equal(render("SECRET", { deletedTime: undefined }).text, null);
  assert.equal(render("Hello", { deletedTime: undefined, deletedDateTime: null }).text, "Hello");
  assert.equal(render("SECRET", { messageType: "unknownFutureValue" }).text, null);
  assert.throws(() => render("x".repeat(4097)), { code: "too_large" });
});

test("only the assigned task route accepts Planner state and discards expanded details", () => {
  const first = new URL("https://graph.microsoft.com/beta/me/planner/tasks/delta");
  const link = first + "?%24expand=details&%24deltatoken=0%257eaa6c4c81-656f-40e8-a2c5-60f4116fa9a4";
  assert.equal(taskDeltaLink(link, first, "provider_error"), link);
  for (const value of [link + "&x", link + "#x", link + "&$deltaToken=x", link.replace("details", "assignments"),
    link.replace("/me/", "/users/u/"), link.replace("/me/", "/x/../me/"), link.replace(".com/", ".com:443/"),
    link.replace("257e", "2526"), link.replace("deltatoken", "skipToken")]) {
    assert.throws(() => taskDeltaLink(value, first, "invalid_cursor"), { code: "invalid_cursor" });
  }
  const row = { id: "A", title: "Title", details: { description: "SECRET" }, assignments: { SECRET: {} } };
  assert.doesNotMatch(JSON.stringify(project("delta", row)), /SECRET/);
  assert.deepEqual(project("delta", { ...row, "@removed": { reason: "deleted" } }), { id: "A", removed: true });
  assert.throws(() => project("delta", { ...row, "@removed": null }));
});

test("To Do and Planner bucket delta states require their exact original parent and token syntax", () => {
  const base = "https://graph.microsoft.com";
  const list = new URL(base + "/v1.0/me/todo/lists/gDbc8U7HGwADDZocJgAAAA%3D%3D/tasks/delta");
  const todo = list.href.replaceAll("%3D", "=") + "?$deltatoken=MoVMZ_DzHG4AhT3WE8VioVS1IXZJ-ArqK5fknOjnKFY";
  const plan = "-W4K7hIak0WlAwgJCn1sEWQABgjH";
  const buckets = new URL(base + "/beta/planner/plans/" + plan + "/buckets/delta");
  const bucket = base + "/beta/planner/plans('" + plan + "')/buckets?deltatoken=0%257eaa6c4c81-656f-40e8-a2c5-60f4116fa9a4";
  assert.equal(taskDeltaLink(todo, list, "provider_error"), todo);
  assert.equal(taskDeltaLink(bucket, buckets, "provider_error"), bucket);
  for (const value of [todo.replace("gDbc", "Other"), todo + "&$top=5", todo.replace("$deltatoken", "$skiptoken"),
    todo.replace("/me/", "/users/u/"), todo.replace("==", "%253D%253D"), bucket]) {
    assert.throws(() => taskDeltaLink(value, list, "invalid_cursor"), { code: "invalid_cursor" });
  }
  for (const value of [bucket.replace(plan, "Other"), bucket.replace("buckets", "tasks"), bucket + "&$select=id",
    bucket.replace("257e", "2526"), bucket.replace("('", "(%27"), bucket.replace("/plans(", "/x/../plans("), todo]) {
    assert.throws(() => taskDeltaLink(value, buckets, "provider_error"), { code: "provider_error" });
  }
});
