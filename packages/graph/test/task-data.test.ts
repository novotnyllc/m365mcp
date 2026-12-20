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
    description: "Read the plan", checklist: { "00000000-0000-4000-8000-000000000001": step },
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

test("Planner requirements preserve unknown flags and suppress URL-like labels, raw keys and metadata", () => {
  const id = "00000000-0000-4000-8000-00000000000a";
  const step = { title: "Read", isChecked: true };
  const data = { checklist: { [id]: step } };
  const expected = { title: "Read", isChecked: true, lastModifiedDateTime: null };
  const projectRow = (row: object) => project("requirements", row);
  assert.deepEqual(projectRow({}), { approvalRequired: null, checklist: null, references: null });
  assert.deepEqual(projectRow(data), {
    approvalRequired: null, checklist: [{ ...expected, required: null }], references: null,
  });
  assert.deepEqual(projectRow({ ...data, completionRequirements: {
    approvalRequirement: { isApprovalRequired: false }, checklistRequirement: { requiredChecklistItemIds: [] },
  } }), { approvalRequired: false, checklist: [{ ...expected, required: false }], references: null });
  for (const label of ["https://example.invalid", "http%253A%252F%252Fhidden", "example.invalid", "a@b", "x&amp;y", "＜b＞"]) {
    assert.deepEqual(projectRow({ checklist: { [id]: { title: label } }, references: { "https%3A//SECRET": { alias: label, type: label } } }),
      { approvalRequired: null, checklist: [{ title: null, isChecked: null, required: null, lastModifiedDateTime: null }],
        references: [{ alias: null, type: null, lastModifiedDateTime: null }] });
  }
  const withIds = (requiredChecklistItemIds: unknown) => ({
    ...data, completionRequirements: { checklistRequirement: { requiredChecklistItemIds } },
  });
  for (const invalid of [withIds("invalid"), withIds(["bad"]), withIds([id, id.toUpperCase()]), withIds([id.replace("a", "b")]),
    { checklist: { [id]: step, [id.toUpperCase()]: step } }, { checklist: { [id]: { isChecked: "false" } } },
    { checklist: { [id]: { lastModifiedDateTime: "bad" } } }, { references: { "https://example.invalid": { lastModifiedDateTime: "bad" } } },
    { completionRequirements: { approvalRequirement: { isApprovalRequired: "false" } } }, { completionRequirements: [] }]) {
    assert.throws(() => projectRow(invalid), { code: "provider_error" });
  }
  assert.throws(() => projectRow(withIds(Array(101).fill(id))), { code: "too_large" });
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
  const link = first + "?%24expand=details&%24deltatoken=0%257e00000000-0000-4000-8000-000000000002";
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
  const list = new URL(base + "/v1.0/me/todo/lists/TestList%3D%3D/tasks/delta");
  const todo = list.href.replaceAll("%3D", "=") + "?$deltatoken=test_state-1";
  const plan = "TestPlan00000000000000000001";
  const buckets = new URL(base + "/beta/planner/plans/" + plan + "/buckets/delta");
  const bucket = base + "/beta/planner/plans('" + plan + "')/buckets?deltatoken=0%257e00000000-0000-4000-8000-000000000002";
  assert.equal(taskDeltaLink(todo, list, "provider_error"), todo);
  assert.equal(taskDeltaLink(bucket, buckets, "provider_error"), bucket);
  for (const value of [todo.replace("TestList", "Other"), todo + "&$top=5", todo.replace("$deltatoken", "$skiptoken"),
    todo.replace("/me/", "/users/u/"), todo.replace("==", "%253D%253D"), bucket]) {
    assert.throws(() => taskDeltaLink(value, list, "invalid_cursor"), { code: "invalid_cursor" });
  }
  for (const value of [bucket.replace(plan, "Other"), bucket.replace("buckets", "tasks"), bucket + "&$select=id",
    bucket.replace("257e", "2526"), bucket.replace("('", "(%27"), bucket.replace("/plans(", "/x/../plans("), todo]) {
    assert.throws(() => taskDeltaLink(value, buckets, "provider_error"), { code: "provider_error" });
  }
});
