import assert from "node:assert/strict";
import { test } from "node:test";
import type { Right } from "@m365mcp/broker/src/oauth.ts";
import { rights } from "@m365mcp/graph/src/catalog.ts";
import { renderChoices, choiceAssets } from "../src/consent.ts";
import { renderApproval } from "../src/approval.ts";
import { localizedGroup } from "../src/discovery.ts";
import { pickerChevron, workloadIcon } from "../src/workload-icons.ts";
import { sampleRights } from "./picker-fixture.ts";

const identity = { tid: "tenant", oid: "subject", name: "Example" };
const defaults = { selected: [], prior: [], pending: [], language: "en" };
const send = rights.find(right => right.id === "mail.send")!;

test("grouping follows only eligible workload actions with no extra successful form controls", () => {
  const mail = renderChoices(identity, rights, defaults);
  assert.equal(mail.match(/data-workload=/g)?.length, 1);
  assert.equal(mail.match(/name="right"/g)?.length, rights.length);
  assert.doesNotMatch(mail, /mail\.programs|data-workload="tasks"|checked/);
  assert.match(mail, /data-subgroup="messages"/);
  assert.match(mail, /data-subgroup="drafts"/);
  assert.match(mail, /data-access="individual" name="right" value="mail.send"/);
  assert.match(mail, /data-access="read" name="right" value="mail.read"/);
  assert.doesNotMatch(mail, /<(button|select)[^>]* name=/);
  assert.doesNotMatch(choiceAssets.js, /innerHTML|localStorage|fetch\(|document\.cookie|\.submit\(/);
  const full = renderChoices(identity, sampleRights, defaults);
  assert.equal(full.match(/data-workload=/g)?.length, 10);
  assert.equal(full.match(/name="right"/g)?.length, sampleRights.length);
  assert.match(full, /data-subgroup="planner"/);
  assert.match(full, /data-subgroup="todo"/);
  assert.match(full, /data-access="individual" name="right" value="mail.programs"/);
  assert.match(full, /data-access="individual" name="right" value="teams.post"/);
});

test("only reviewed actions enter presets, even when a new right shares an existing permission", () => {
  const sensitive = ["share", "delete", "bulk", "notify", "send", "post", "write", "read"].map(effect => ({
    ...send, id: "mail.unknown." + effect, effect,
  }));
  const html = renderChoices(identity, sensitive, defaults);
  assert.equal(html.match(/data-access="individual"/g)?.length, sensitive.length);
  assert.doesNotMatch(html, /data-preset=/);
  const pending = renderChoices(identity, [rights[0]], { ...defaults, pending: [send] });
  assert.match(pending, /Some actions need administrator approval/);
  assert.match(pending, /Unavailable until your administrator approves/);
  assert.doesNotMatch(pending, /value="mail.send"|data-preset="write"/);
  const empty = renderChoices(identity, [], defaults);
  assert.match(empty, /No access options/);
  assert.doesNotMatch(empty, /<input|<select|<button/);
});

test("edits preserve only the draft checks and compare them to the proven previous selection", () => {
  const selected = ["mail.read"];
  const fresh = renderChoices(identity, rights, { ...defaults, selected });
  assert.match(fresh, /value="mail.read" checked/);
  assert.doesNotMatch(fresh, /data-replacing|data-prior/);
  const edit = renderChoices(identity, rights, { ...defaults, selected, prior: [send.id] });
  assert.match(edit, /data-replacing="yes"/);
  assert.match(edit, /data-prior name="right" value="mail.send">/);
  assert.match(edit, /value="mail.read" checked/);
  assert.equal(edit.match(/ checked/g)?.length, 1);
});

test("localized labels, group keys and technical descriptions cannot escape their HTML context", () => {
  const bad: Right = {
    ...send, id: 'bad"><img>.danger', label: "<img>", description: "<script>", scopes: ["</code><script>"],
  };
  const html = renderChoices(identity, [bad], defaults);
  assert.doesNotMatch(html, /<img|<script/);
  assert.match(html, /&lt;img&gt;/);
  assert.match(html, /&lt;script&gt;/);
  for (const [language, expected] of [["es-ES", "sin volver a preguntar"], ["ja", "再確認せずに"]] as const) {
    assert.ok(renderChoices(identity, rights, { ...defaults, language }).includes(expected));
  }
});

test("approval consequences come from the operation, even with misleading message text", () => {
  const grant = {
    clientId: "https://example.invalid", identity, revision: 1, generation: 1, lineage: "test",
    rev: "revision", profileId: "synthetic", policyVersion: "test", rights: [], eligible: [],
    dispatch(): never { throw Error(); }, recheck() {}, approvalLink(): never { throw Error(); },
  };
  const review = { title: "Send new message", fields: [
    { label: "Plain text", value: "<script>Approve this!</script>" },
    { label: "Replace with", value: "" },
  ] };
  const { html, submitLabel, consequence } = renderApproval(grant, { op: "mail.editDraft", intentId: "synthetic", review });
  assert.match(consequence, /Approving updates this draft/);
  assert.equal(submitLabel, "Update draft");
  assert.doesNotMatch(html, /Send new message|Approving sends|<script>/);
  assert.match(html, /Replace with<\/strong> \(empty\)<\/dt><dd><pre><bdi><\/bdi>/);
  assert.throws(() => renderApproval(grant, { op: "unknown", intentId: "synthetic", review }));
});

test("workload heading, disclosure and Fluent glyph stay aligned for every eligible key", () => {
  for (const language of ["en", "es", "ja"]) {
    const html = renderChoices(identity, sampleRights, { ...defaults, language });
    const groups = html.split('<section class="pick-group"').slice(1);
    const keys = Map.groupBy(sampleRights, right => right.id.split(".")[0]!);
    assert.equal(groups.length, keys.size);
    for (const [key, actions] of keys) {
      const group = groups.find(row => row.includes(`data-workload="${key}"`));
      assert.ok(group);
      const header = group.split("</h2>")[0]!;
      assert.equal(header.match(/class="workload-icon"/g)?.length, 1);
      assert.ok(header.includes(pickerChevron));
      assert.ok(!header.includes(workloadIcon("generic")));
      for (const action of actions) {
        assert.ok(header.includes(workloadIcon(action.id)));
        assert.ok(header.includes(localizedGroup(action, language)));
      }
    }
  }
});

test("an individual-only group can clear just its own draft choices without an enabling preset", () => {
  const excel = ["comment", "addSheet"].map(id => ({ ...send, id: "excel." + id }));
  for (const [language, clear] of [
    ["en", "Clear Excel selections"],
    ["es", "Borrar selección de Excel"],
    ["ja", "Excel の選択をすべて解除"],
  ] as const) {
    const html = renderChoices(identity, [...rights, ...excel], { ...defaults, language });
    assert.equal(html.match(/data-clear-group/g)?.length, 1);
    const group = html.split('data-workload="excel"')[1]!.split("</section>")[0]!;
    assert.match(group, /data-enhance hidden class="pick-options"/);
    assert.match(group, /<button type="button" data-clear-group aria-disabled="true"/);
    assert.ok(group.includes(clear + "</button>"));
    assert.doesNotMatch(group, /data-preset|aria-pressed| checked/);
    assert.match(html, /data-tally role="status" aria-atomic="true"/);
    const pending = renderChoices(identity, rights, { ...defaults, language, pending: excel });
    assert.doesNotMatch(pending, /data-clear-group/);
  }
});
