import assert from "node:assert/strict";
import test from "node:test";
import { locationReads } from "@m365mcp/graph/src/reads/file-locations.ts";
import { locales, release } from "../src/release-selection.ts";

const examples = {
  "files.teams.libraries": ["Show the document libraries in my Teams team", "¿Qué bibliotecas tiene mi equipo?", "チームのライブラリ名を教えて"],
  "files.shared.library": ["Show our Microsoft 365 group's library", "¿Cuál es la biblioteca de mi grupo?", "このグループの既定のライブラリを教えて"],
  "files.sharepoint.libraries": ["Which libraries are on this SharePoint site?", "Mostrar las bibliotecas del sitio", "このサイトのライブラリ一覧"],
  "files.sharepoint.default": ["What's the default library of this site?", "Mostrar la biblioteca predeterminada del sitio", "このサイトの既定のライブラリ名は？"],
  "files.teams.root": ["Show the top level of a team's library", "Mostrar los archivos en la raíz de la biblioteca del equipo", "参加チームのライブラリ直下の項目を表示"],
  "files.shared.root": ["List items at the root of our group's library", "Ver archivos del primer nivel de la biblioteca del grupo", "グループのライブラリのルートにある項目を教えて"],
  "files.sharepoint.root": ["List top-level files in this site's library", "Mostrar los elementos de la raíz de la biblioteca de SharePoint", "このサイトのライブラリ直下のファイルは？"],
};

async function match(task, locale, op, state) {
  const include = r => r.id !== op || state === "on";
  const grant = {
    rev: "synthetic", rights: release.rights.filter(include),
    eligible: release.rights.filter(r => state !== "hidden" || include(r))
      .map(r => ({ ...r, status: r.id === op ? state : "on" })),
    recheck() {},
    dispatch() { assert.fail("discovery must not dispatch"); },
  };
  const reply = await release.discovery.discover(grant, { task, locale }, {});
  return reply.split("\n").slice(1);
}

for (const { operation: { op, label } } of locationReads) {
  test(op + " identifies only the requested library origin and depth", async () => {
    for (const [i, locale] of locales.entries()) {
      for (const task of [label[locale], examples[op][i]]) {
        const active = await match(task, locale, op, "on");
        assert.equal(active[0].split("(")[0], op, task);
        assert.equal(active.length, 1, task);
        for (const state of ["off", "pending"]) {
          const [line, hint] = await match(task, locale, op, state);
          assert.equal(line, op + " " + label[locale] + " " + state, task);
          assert.ok(hint);
        }
        const hidden = await match(task, locale, op, "hidden");
        assert.equal(hidden.length, 1, task);
        assert.match(hidden[0], /^(Clarify|Aclara|アクセスを変更する前に)/, task);
      }
    }
  });
}

test("ambiguous, unsupported and unrelated requests cannot suggest a library permission", async () => {
  for (const [locale, task] of [
    ["en", "List libraries shared with me"],
    ["es", "Ver las bibliotecas del equipo y del grupo"],
    ["ja", "チームのライブラリにあるファイルの本文を確認"],
    ["en", "Show my files"],
    ["es", "Ver mis grupos de Microsoft 365"],
    ["ja", "参加しているチームを一覧表示"],
  ]) {
    const lines = await match(task, locale, "", "on");
    assert.doesNotMatch(lines.join("\n"), /files\.(teams|shared|sharepoint)\./, task);
  }
});
