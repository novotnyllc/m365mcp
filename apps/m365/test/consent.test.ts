import assert from "node:assert/strict";
import { test } from "node:test";
import { abilities, abilityScopes, levelFor } from "@m365mcp/graph/src/abilities.ts";
import { levelScopes, type LevelName } from "@m365mcp/graph/src/scopes.ts";
import { choiceAssets, renderChoices, resolve, subtitle } from "../src/consent.ts";

const levels = (Object.keys(levelScopes) as LevelName[]).map(id => ({ id, clientId: id, scopes: levelScopes[id] }));
const context = { language: "en", check: false, empty: false, details: "<dl>details</dl>" };

test("every ability is one unticked box with plain words, and scope names stay in the technical details", () => {
  for (const [language, words] of Object.entries({
    en: [/Mail/, /Send as you/, /Edit, delete and invite people/, /AI can see whatever it reads.*without asking you again.*Not affiliated/],
    es: [/Correo/, /Enviar en tu nombre/, /Editar, eliminar e invitar a personas/, /IA pueden ver todo.*sin volver a preguntarte.*Sin afiliación/],
    ja: [/メール/, /あなたの名前で送信/, /編集、削除、出席者の招待/, /AI は、読み取った内容.*再確認なしで.*提携していません/],
  })) {
    assert.match(subtitle(language), /Outlook.*Teams.*OneDrive/);
    for (const offered of [levels, levels.slice(0, 2), levels.slice(0, 1)]) {
      const html = renderChoices(offered, { ...context, language }).replace(/\s+/g, " ");
      const values = [...html.matchAll(/name="choice" value="([^"]+)"/g)].map(match => match[1]);
      assert.deepEqual(values, abilities.filter(ability => offered.some(({ id }) => id === levelFor([ability]))));
      assert.doesNotMatch(html, / checked|undefined|<script/);
      const [page, technical] = html.split('<details class="technical">') as [string, string];
      assert.doesNotMatch(page, /<code|\.Read|details<\/dl>/);
      assert.match(technical, /<dl>details<\/dl>/);
      for (const value of values) for (const scope of abilityScopes[value as keyof typeof abilityScopes]) assert.ok(technical.includes("<code>" + scope + "</code>"));
      if (offered.length === 3) for (const word of words) assert.match(page, word);
    }
  }
  assert.match(renderChoices(levels, context), /<span hidden>Tick something first/);
  assert.match(renderChoices(levels, { ...context, empty: true }), /<span>Tick something first/);
  const local = renderChoices(levels, { ...context, check: true });
  assert.match(local, /local app can see[^]*2 hours/);
  assert.doesNotMatch(local, /its AI|90 days/);
  assert.match(choiceAssets.css, /forced-colors/);
});

test("a selection uses the smallest application, and includes what each choice depends on", () => {
  assert.deepEqual(resolve(["calendar.read", "calendar.edit"]), { level: "standard", selected: ["calendar.read", "calendar.edit"] });
  assert.deepEqual(resolve(["mail.read"]), { level: "read-only", selected: ["mail.read"] });
  assert.deepEqual(resolve(["calendar.read", "mail.send"]), { level: "elevated", selected: ["mail.read", "mail.send", "calendar.read"] });
  assert.deepEqual(resolve(["files.sites"]), { level: "elevated", selected: ["files.read", "files.edit", "files.sites"] });
  assert.deepEqual(resolve([...abilities])?.level, "elevated");
  for (const chosen of [[], ["mail.read", "admin"], ["Mail.Read"], ["constructor"]]) assert.equal(resolve(chosen), undefined);
});
