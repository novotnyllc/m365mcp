import assert from "node:assert/strict";
import { test } from "node:test";
import { delegatedScopes } from "@m365mcp/graph/src/catalog.ts";
import { choiceAssets, renderChoices, subtitle } from "../src/consent.ts";
import { entry, scopes } from "../src/scopes.ts";

const identity = { tid:"fixture", oid:"account", name:"<untrusted>" };
const options = { selected: [], prior: [], clientName: "Codex" } as const;
test("every delegated permission has an independent native checkbox, including User.Read", () => {
  assert.equal(scopes.length, 54);
  assert.deepEqual(scopes.map(s => s.id), delegatedScopes);
  for (const language of ["en", "es", "ja"]) {
    const html = renderChoices(identity, scopes, { ...options, language });
    assert.ok(subtitle(language).includes("Microsoft 365"));
    assert.doesNotMatch(html, /<untrusted>|\schecked\b|\sdisabled\b|<script|name="right"/);
    const values = [...html.matchAll(/<input type="checkbox" name="scope" value="([^"]+)"/g)].map(m => m[1]);
    assert.deepEqual(values.sort(), [...delegatedScopes].sort());
    assert.match(html, /without a second confirmation|sin otra confirmación|再確認せず/);
    assert.equal((html.match(/class="workload-icon"/g) ?? []).length, 9);
    for (const id of delegatedScopes) {
      assert.ok(html.includes("<code>" + id + "</code>"), id);
      const { text, mode } = entry(id);
      assert.equal(new Set(text).size, 3);
      assert.equal(["write", "send"].includes(mode), /Write|\.Send$|\.Create$/.test(id), id);
    }
  }
  assert.throws(() => entry("Not.A.Permission"));
  assert.ok(choiceAssets.js.includes("Enter"));
  assert.ok(choiceAssets.css.includes("forced-colors"));
});

test("a replacement displays only permitted scopes and retains the exact earlier selection", () => {
  const mail = scopes.filter(s => s.id === "Mail.Read" || s.id === "Mail.Send");
  const html = renderChoices(identity, mail, { ...options, language: "en", prior: ["Mail.Read"], selected: ["Mail.Read"] });
  assert.match(html, /value="Mail.Read" checked/);
  assert.doesNotMatch(html, /value="Mail.Send" checked|User.Read|data-mode="write"/);
  assert.match(html, /data-mode="send"/);
  const check = renderChoices(identity, mail, { ...options, language: "en", clientName: "Connection check" });
  assert.doesNotMatch(check, /Codex|model/);
});
