import assert from "node:assert/strict";
import { test } from "node:test";
import { delegatedScopes } from "@m365mcp/graph/src/catalog.ts";
import { choiceAssets, renderChoices, subtitle } from "../src/consent.ts";
import { entry, scopes } from "../src/scopes.ts";

const identity = { tid:"fixture", oid:"account", name:"<untrusted>" };
test("every delegated permission starts unchecked, including User.Read", () => {
  assert.equal(scopes.length, 54);
  assert.deepEqual(scopes.map(s => s.id), delegatedScopes);
  const warnings = {
    en: /permissions to request.*Microsoft.*previously approved.*unchecked.*changing data and sending messages.*without a second confirmation/,
    es: /solicita los permisos.*Microsoft.*aprobados anteriormente.*aunque no los marques.*modificar datos y enviar mensajes.*sin otra confirmación/,
    ja: /チェックした権限を要求.*チェックしていなくても.*以前承認された権限.*Microsoft.*データの変更やメッセージの送信.*再確認せず/,
  };
  for (const [language, warning] of Object.entries(warnings)) {
    const html = renderChoices(identity, scopes, { clientName: "Codex", language });
    assert.ok(/Outlook.*Teams.*OneDrive/.test(subtitle(language)));
    assert.doesNotMatch(html, /<untrusted>|\schecked\b|\sdisabled\b|<script|name="right"/);
    const values = [...html.matchAll(/<input type="checkbox" name="scope" value="([^"]+)"/g)].map(m => m[1]);
    assert.deepEqual(values.sort(), [...delegatedScopes].sort());
    const beforeChoices = html.slice(0, html.indexOf('<input type="checkbox"'));
    assert.match(beforeChoices.match(/<p class="warning">(.+?)<\/p>/)?.[1] ?? "", warning);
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

test("a single eligible group opens with only its permitted scopes, all unchecked", () => {
  const mail = scopes.filter(s => s.id === "Mail.Read" || s.id === "Mail.Send");
  for (const clientName of ["Codex", "Connection check"] as const) {
    const html = renderChoices(identity, mail, { clientName, language: "en" });
    assert.match(html, /<details open>/);
    assert.deepEqual([...html.matchAll(/name="scope" value="([^"]+)"/g)].map(m => m[1]).sort(), ["Mail.Read", "Mail.Send"]);
    assert.doesNotMatch(html, /\schecked\b|\sdisabled\b|User.Read|data-mode="write"/);
    assert.match(html, /data-mode="send"/);
    assert.deepEqual([...html.matchAll(/data-pick="(\w+)"/g)].map(m => m[1]), ["read", "all"]);
    if (clientName === "Connection check") assert.doesNotMatch(html, /Codex|model/);
  }
});
