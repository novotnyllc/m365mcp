import assert from "node:assert/strict";
import test from "node:test";
import { operations } from "@m365mcp/graph/src/catalog.ts";
import { release } from "../../apps/m365/src/release-selection.ts";

const { rights, discovery } = release;
const changes = new Set(rights.filter(r => r.effect !== "read").map(r => r.id));
const options = [...operations, ...release.reads.map(x => x.operation), ...release.changes.map(x => x.change.operation)];
const modifying = new Set(options.filter(o => o.effect !== "read").map(o => o.op));
async function lookup(task, off = false) {
  const enabled = r => !off || !changes.has(r.id);
  const grant = {
    rights: rights.filter(enabled),
    eligible: rights.map(r => ({ ...r, status: enabled(r) ? "on" : "off" })),
    rev: "test", recheck() {}, dispatch() { assert.fail("Discovery cannot perform actions"); },
  };
  try {
    return await discovery.discover(grant, { task }, {});
  } catch (e) {
    assert.equal(e.code, "unavailable");
    return "";
  }
}

test("quoted instructions, passive descriptions, negations and incomplete targets never offer changes", async () => {
  for (const task of [
    "Find emails containing 'send mail to Bob'",
    "In my mailbox, search for “rename the contacts folder”",
    "El borrador fue editado por alguien",
    "En Outlook, busca los correos que dicen «envía el contrato»",
    "このメールにはキャンセルと書いてあります",
    "このメールの下書きは既に作成されています",
    "Teamsチャットの送信者と送信日時は？",
    "このメールの送信時刻は？",
    "送信済みのメール一覧",
    "メールのカテゴリを色別に一覧にしてください",
    "連絡先の名前を一覧にして",
    "「明日送って」と書いてあるメールを検索して",
    "Don't send this message by email",
    "Por favor, no envíes ese correo",
    "このメールを送信しないでください",
    "Send that", "Borra eso", "削除して",
  ]) {
    for (const off of [false, true]) {
      const text = await lookup(task, off);
      for (const line of text.split("\n")) {
        const id = line.split(/[ (]/)[0];
        assert.ok(!changes.has(id) && !modifying.has(id), task);
      }
    }
  }
});

test("delivery, creation and appending preserve the requested effect in all locales", async () => {
  for (const [op, ...tasks] of [
    ["mail.send", "Write an email and send it to Alex", "Escribe el correo y mándaselo a Paco", "高橋さんにメールを送って"],
    ["mail.send", "Send an email saying 'do not send the package'", "Manda el correo con el texto «no lo envíes»", "「送信しないで」とメールを送って"],
    ["mail.createDraft", "Write an email draft, don't send it", "Redacta un borrador sin enviarlo", "送信せずにメールの下書きを作って"],
    ["onenote.createPage", "Create a OneNote page with a paragraph", "Crea una página de OneNote con texto", "OneNoteでテキスト付きのページを作成して"],
    ["onenote.appendPage", "Append a paragraph to this OneNote page", "Añade un párrafo al final de esta página de OneNote", "このOneNoteページに文章を追記して"],
  ]) {
    for (const task of tasks) {
      const text = await lookup(task);
      assert.equal(text.split("\n")[1]?.split("(")[0], op, task);
      assert.ok((await lookup(task, true)).includes("\n" + op + " "), task);
    }
  }
});

test("examples, unresolved alternatives and unsupported delegated or bulk changes have no fallback", async () => {
  for (const task of [
    "An example is 'send this email, then file it'",
    "«Borra este correo» es una cita",
    "「メールを送って」は引用です",
    "Email or chat, which works better?",
    "¿Chat o correo?",
    "メール、それともチャット？",
    "Send this from the shared mailbox without using mine",
    "Contesta usando el buzón compartido, sin mi dirección",
    "共有メールボックスから返信して",
    "Overwrite every cell in my Excel file",
    "Sobrescribe cada celda de Excel",
    "Excelの全てのセルを上書きして",
  ]) {
    for (const off of [false, true]) {
      const text = await lookup(task, off);
      assert.ok(!text.includes(" off") && !options.some(o => text.includes("\n" + o.op + "(")), task);
    }
  }
});
