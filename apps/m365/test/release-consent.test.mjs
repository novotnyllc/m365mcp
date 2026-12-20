import assert from "node:assert/strict";
import test from "node:test";
import { describeChoice } from "../src/consent.ts";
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
