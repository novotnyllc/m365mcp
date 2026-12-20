import assert from "node:assert/strict";
import test from "node:test";
import { programRight } from "../src/program-policy.ts";
import { describeChoice, groupChoice, renderChoices } from "../src/consent.ts";
import { locales, release } from "../src/release-selection.ts";

const disabled = {
  rev: "synthetic", rights: [], eligible: release.rights.map(r => ({ ...r, status: "off" })),
  recheck() {}, dispatch() { assert.fail("unexpected provider call"); },
  approvalLink() { assert.fail("unexpected approval"); },
};
const store = {
  put() { assert.fail("unexpected continuation"); },
  get() { assert.fail("unexpected cursor"); },
};

test("localized program names distinguish services even with identical task labels", () => {
  for (const locale of locales) {
    const labels = release.programRights.map(right => describeChoice(right, locale).label);
    assert.equal(new Set(labels).size, labels.length);
  }
});

test("only reviewed personal mail changes enter write presets in any workload or locale", () => {
  const eligible = [...release.rights, ...release.programRights, programRight];
  const writes = ["mail.createDraft", "mail.createReply", "mail.editDraft", "mail.move"];
  for (const language of locales) {
    const html = renderChoices({}, eligible, { selected: [], pending: [], language });
    const rows = [...html.matchAll(/<input type="checkbox"[^>]*data-access="([a-z]+)"[^>]*name="right" value="([^"]+)"/g)];
    const access = new Map(rows.map(([, mode, id]) => [id, mode]));
    assert.equal(rows.length, eligible.length);
    assert.deepEqual(rows.filter(([, mode]) => mode === "write").map(([, , id]) => id).sort(), writes);
    for (const right of eligible) {
      const expected = right.mode || right.readChoice?.separate ? "individual" :
        right.effect === "read" ? "read" : writes.includes(right.id) ? "write" : "individual";
      assert.equal(access.get(right.id), expected, right.id);
      assert.equal(groupChoice(right, language).separate, expected === "individual", right.id);
      if (expected === "write") {
        for (const patch of [{ revision: "obsolete" }, { effect: "send" }, { scopes: ["Mail.Send"] }, { limits: {} }]) {
          assert.equal(groupChoice({ ...right, ...patch }, language).separate, true, right.id);
        }
      }
    }
    for (const id of ["mail.send", "mail.remove", "mail.unsubscribe", "mail.recall", "mail.programs"]) {
      assert.equal(access.get(id), "individual", id);
    }
  }
});

test("filing and draft editing disclose independent permissions and the version check's tested limits", () => {
  const move = release.rights.find(r => r.id === "mail.move");
  const edit = release.rights.find(r => r.id === "mail.editDraft");
  for (const locale of locales) {
    const filing = describeChoice(move, locale).description;
    assert.match(filing, /Read mail|Leer correo|メールの読み取り/);
    assert.match(filing, /Deleted Items|Elementos eliminados|削除済みアイテム/);
    const editing = describeChoice(edit, locale).description;
    assert.match(editing, /version check|comprueba la versión|バージョンを確認/);
    assert.match(editing, /Only subject edits|Solo se probaron conflictos al editar el asunto|件名の編集だけ/);
    assert.match(editing, /Unsynced|sin sincronizar|未同期/);
  }
});

test("each eligible disabled read is findable by its localized picker label without executing anything", async () => {
  for (const { right } of release.reads) {
    const option = release.rights.find(r => r.id === right.id);
    for (const locale of locales) {
      const { label } = describeChoice(option, locale);
      const result = await release.discovery.discover(disabled, { task: label, locale }, store);
      assert.equal(result.split("\n")[1], right.id + " " + label + " off");
      assert.match(result, { en: /reconnect/, es: /vuelve a conectar/, ja: /再接続/ }[locale]);
      assert.doesNotMatch(result, /https?:|example |args |\(\) ->/);
    }
  }
});

test("missing producers suppress the option and unrelated requests have no reconnect prompt", async () => {
  const hidden = { ...disabled, eligible: disabled.eligible.filter(r => r.id !== "onenote.sharedNotebooks") };
  const shared = release.rights.find(r => r.id === "onenote.sharedText");
  const subject = describeChoice(shared, "en").label;
  const result = await release.discovery.discover(hidden, { task: subject }, store);
  assert.ok(!result.includes(shared.id) && !result.includes(subject));
  const read = release.rights.find(r => r.id === "mail.read");
  const mail = { ...hidden, rights: [read], eligible: hidden.eligible.map(r => r.id === read.id ? { ...r, status: "on" } : r) };
  const unrelated = await release.discovery.discover(mail, { task: "Find unread mail" }, store);
  assert.match(unrelated, /mail\.unread\(/);
  assert.doesNotMatch(unrelated, /reconnect|onenote|admin-pending/);
});
