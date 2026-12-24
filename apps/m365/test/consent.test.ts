import assert from "node:assert/strict";
import { test } from "node:test";
import { levelScopes, type LevelName } from "@m365mcp/graph/src/scopes.ts";
import { choiceAssets, renderChoices, subtitle } from "../src/consent.ts";

const levels = (Object.keys(levelScopes) as LevelName[]).map(id => ({ id, clientId: id, scopes: levelScopes[id] }));
const consequences = {
  en: { read: /shared mail.*read requests and built-in searches only/, standard: /delete mail.*send invitations.*public link/,
    elevated: /send email and Teams messages as you.*forward future mail.*SharePoint/, sees: /AI model can see.*does not ask again/,
    after: /Connect authorizes.*without another prompt.*Cancel returns.*without granting/, lasting: /lower level leaves earlier.*30 days unused or 90 days/ },
  es: { read: /correo compartido.*solicitudes de lectura y búsquedas integradas/, standard: /eliminar correo.*enviar invitaciones.*enlace público/,
    elevated: /enviar correo y mensajes de Teams en tu nombre.*reenviar el correo futuro.*SharePoint/, sees: /modelo de IA pueden ver.*no vuelve a preguntar/,
    after: /Conectar autoriza.*sin pedir nada más.*Cancelar vuelve.*sin conceder/, lasting: /nivel inferior no desactiva.*30 días sin uso o 90 días/ },
  ja: { read: /共有メール.*読み取り要求と組み込みの検索だけ/, standard: /メール.*削除.*招待が送信.*公開リンク/,
    elevated: /メールと Teams メッセージを送信.*転送.*SharePoint/, sees: /AI モデル.*確認を求めることはありません/,
    after: /承認されます.*自動で完了.*アクセスを許可せずに/, lasting: /以前の接続は有効.*30 日間.*90 日/ },
};

test("each offered level is one radio with its consequences and exact permissions, and Read-only is checked", () => {
  for (const [language, text] of Object.entries(consequences)) {
    assert.match(subtitle(language), /Outlook.*Teams.*OneDrive/);
    for (const offered of [levels, levels.slice(0, 2), levels.slice(0, 1)]) {
      const html = renderChoices(offered, { language, check: false }).replace(/\s+/g, " ");
      assert.deepEqual([...html.matchAll(/<input type="radio" name="level" value="([^"]+)"( checked)?>/g)].map(m => [m[1], !!m[2]]),
        offered.map(({ id }, i) => [id, i === 0]));
      const blocks = html.split('<div class="level">').slice(1);
      offered.forEach(({ id, scopes }, i) => {
        const [label, details] = blocks[i]!.split("</label>");
        // The consequences are in the label, so a screen reader announces them with the option.
        assert.match(label!, { "read-only": text.read, standard: text.standard, elevated: text.elevated }[id]);
        assert.doesNotMatch(label!, /<details|<code/);
        const list = details!.slice(details!.indexOf("<ul>"), details!.indexOf("</ul>"));
        assert.deepEqual([...list.matchAll(/<code>([^<]+)<\/code>/g)].map(m => m[1]), scopes);
        assert.ok(details!.includes("(" + scopes.length + ")</summary>") && details!.includes("<code>offline_access</code>"));
      });
      for (const rule of [text.sees, text.after, text.lasting]) assert.match(html, rule);
      assert.match(html, /Not affiliated with Microsoft|Sin afiliación con Microsoft|Microsoft とは提携していません/);
      assert.doesNotMatch(html, /<script|leak|recommended/i);
    }
  }
  assert.match(choiceAssets.css, /forced-colors/);
});

test("the operator check names a local app and its two-hour limit in place of an AI model", () => {
  for (const [language, local, limit] of [["en", /local app/, /2 hours/], ["es", /aplicación local/, /2 horas/], ["ja", /ローカルアプリ/, /2 時間/]] as const) {
    const html = renderChoices(levels, { language, check: true });
    assert.match(html, local);
    assert.match(html, limit);
    assert.doesNotMatch(html, /AI model|modelo de IA|AI モデル|90/);
  }
});
