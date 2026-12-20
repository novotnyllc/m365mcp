import assert from "node:assert/strict";
import test from "node:test";
import { digest } from "@m365mcp/broker/src/clients.ts";
import { newIntentId } from "../src/effects.ts";
import { Keyring, subject } from "@m365mcp/broker/src/state.ts";
import { describeChoice } from "../src/consent.ts";
import { copy } from "@m365mcp/graph/src/changes/mail-actions.ts";
import { release } from "../src/release-selection.ts";
import { approvedChange } from "../src/approval-registrations.ts";
import { setup } from "./effect-fixture.mjs";

const op = "mail.copy";
const producers = ["mail.messages.targets", "mail.folders.targets", "mail.folders.get"];

const languageChecks = {
  en: [/may include attachments, inline images.*Only message metadata is checked.*not verified/s,
    /Inline images may still be present/, /Accepted.*new copy ID.*metadata matched.*not verified.*duplicate/s],
  es: [/puede incluir adjuntos, imágenes insertadas.*Solo se comprueban los metadatos/s,
    /puede haber imágenes insertadas/, /Aceptado.*nuevo identificador de copia.*metadatos.*No se verificaron.*duplicados/s],
  ja: [/添付ファイル、本文内の画像.*メタデータのみ.*検証しません/s,
    /本文内に画像がある場合/, /受付済み.*新しいコピー ID.*メタデータは一致.*未検証.*重複/s],
};

for (const mode of ["en", "es", "ja", "lost", "mismatch"]) {
  test("mail copy reviews both folder paths and returns a qualified receipt once for " + mode, async t => {
    const uncertain = mode === "lost" || mode === "mismatch";
    const language = uncertain ? "en" : mode;
    const hasAttachments = mode === "es";
    const entry = release.changes.find(c => c.change === copy);
    assert.ok(entry);
    assert.throws(() => approvedChange({ ...copy }));
    const choices = [entry];
    const { f, calls, connect, preview, restart, row } = setup(t, release.reads.filter(r => producers.includes(r.right.id)), choices);
    const account = await connect(["mail.read", ...producers, op]);
    const message = {
      id: "SOURCE=", parentFolderId: "FROM=", subject: "Paper <quote>", isDraft: false, hasAttachments, categories: [], flag: null,
      body: { content: "Private body" }, attachments: [{ id: "privateFile", isInline: !hasAttachments }],
      changeKey: "V1", internetMessageId: "<private@example.test>", conversationId: "THREAD=",
      from: { emailAddress: { address: "author@example.test" } }, sender: { emailAddress: { address: "sender@example.test" } },
    };
    const folder = { id: "TO=", displayName: "Archive", parentFolderId: "WORK=", wellKnownName: null, isHidden: false,
      unreadItemCount: 1, totalItemCount: 1, childFolderCount: 0 };
    const folders = {
      msgfolderroot: { id: "ROOT=" }, deleteditems: { id: "TRASH=" }, "TO=": folder,
      "FROM=": { ...folder, id: "FROM=", parentFolderId: "PERSONAL=" },
      "PERSONAL=": { ...folder, id: "PERSONAL=", displayName: "Personal", parentFolderId: "ROOT=" },
      "WORK=": { ...folder, id: "WORK=", displayName: "Work", parentFolderId: "ROOT=" },
    };
    f.graph = request => {
      const path = new URL(request.url).pathname;
      if (path.endsWith("/messages")) return Response.json({ value: [message] });
      if (path.endsWith("/mailFolders")) return Response.json({ value: [folder] });
      if (request.method === "POST") {
        if (mode === "lost") throw Error("response lost");
        return Response.json({ ...message, id: "NEW=", parentFolderId: folder.id, changeKey: "V2",
          hasAttachments: mode === "mismatch" ? !hasAttachments : hasAttachments,
          body: { content: "Different body" }, attachments: [{ id: "changedFile", isInline: !hasAttachments }] }, { status: 201 });
      }
      const key = decodeURIComponent(path.split("/").at(-1));
      return Response.json(key === message.id ? message : folders[key]);
    };
    const messageId = (await account.read("mail.messages.targets")).items[0].id;
    const folderId = (await account.read("mail.folders.targets")).items[0].id;
    const destinationId = (await account.read("mail.folders.get", { folderId })).items[0].id;
    const request = { op, args: { messageId, destinationId } };
    await assert.rejects(account.propose({ op, args: { messageId, destinationId: folderId } }));
    if (mode === "en") {
      // A queued approval with superseded consequence text must not authorize
      // dispatch under the new contract, even with the same request arguments.
      choices[0] = { ...entry, translations: { ...entry.translations,
        es: { ...entry.translations.es, consequence: "Texto anterior." } } };
      restart();
      const outdated = await account.propose(request);
      const oldPage = await preview(outdated, {}, "es");
      choices[0] = entry;
      restart();
      const count = calls.length;
      await assert.rejects(account.propose(request, outdated.intentId), { code: "unavailable" });
      assert.equal((await f.consent(oldPage)).status, 400);
      assert.equal(calls.length, count);
    }
    const stale = await preview(await account.propose(request));
    folders["WORK="].displayName = "Changed";
    await f.consent(stale);
    const proposal = await account.propose(request);
    const [impact, inline, accepted] = languageChecks[language];
    const selected = release.rights.find(r => r.id === op);
    assert.match(describeChoice(selected, language).description, impact);
    const page = await preview(await account.propose(request, proposal.intentId), {}, language);
    const html = await page.clone().text();
    assert.match(html, impact);
    if (!hasAttachments) assert.match(html, inline);
    else assert.match(html, /No se comprueban las imágenes insertadas/);
    assert.match(html, /Paper &lt;quote&gt;.*sender@example.test.*author@example.test.*Personal.*Archive.*Changed.*Archive/s);
    const hidden = /SOURCE=|NEW=|THREAD=|TO=|private@example|ref_|privateFile|changedFile|Private body|Different body/;
    assert.doesNotMatch(html, hidden);
    assert(calls.every(r => r.method === "GET"));
    const answer = await f.consent(page, [], "allow", { "Accept-Language": language, Accept: "text/html" });
    const outcome = await answer.text();
    assert.match(outcome, uncertain ? /Unknown.*both folders.*duplicate/s : accepted);
    assert.doesNotMatch(outcome, hidden);
    assert.doesNotMatch(outcome, /Completed|Completado|完了しました/);
    restart();
    const { intentId } = proposal;
    const count = calls.length;
    for (const result of [await account.propose(request, intentId), await account.status(intentId)]) {
      assert.equal(result.status, uncertain ? "Unknown" : "Accepted");
      assert.equal(Object.hasOwn(result, "id"), false);
      assert.match(result.guidance, /both folders in Outlook.*Do not repeat.*duplicate/);
      if (uncertain) assert.doesNotMatch(result.guidance, /new copy ID|metadata matched/);
      else assert.match(result.guidance, /new copy ID.*metadata matched.*inline images were not verified/);
      assert.doesNotMatch(JSON.stringify(result), hidden);
    }
    if (mode === "en") {
      const saved = row(intentId);
      const keys = new Keyring(f.env, f.options.audience);
      const binding = ["m365:receipt:v1", saved.id, saved.lineage, saved.mailbox, saved.expires, account.grant.clientId];
      const current = keys.open(binding, saved.receipt);
      assert.deepEqual(Object.keys(current).sort(), ["hash", "right", "status"]);
      assert.equal(current.status, "Accepted");
    }
    assert.equal(calls.length, count);
    assert.ok(calls.every(r => !/body|content|expand|\/attachments/i.test(r.url)));
    const writes = calls.filter(r => r.method !== "GET");
    assert.equal(writes.length, 1);
    assert.equal(writes[0].url, "https://graph.microsoft.com/v1.0/me/messages/SOURCE%3D/copy");
    assert.deepEqual(await writes[0].json(), { destinationId: folder.id });
  });
}

test("a historical copy receipt without verification evidence cannot attest to the original or the copy", async t => {
  const { f, calls, connect, restart, row, sql } = setup(t,
    release.reads.filter(r => producers.includes(r.right.id)), [approvedChange(copy)]);
  const account = await connect(["mail.read", ...producers, op]);
  const { clientId, identity, lineage } = account.grant;
  const mailbox = subject(identity);
  const keys = new Keyring(f.env, f.options.audience);
  const request = { op, args: copy.operation.example };
  const hash = digest(JSON.stringify([op, request.args]));
  for (const extra of [{}, { id: "NEW=" }]) {
    const intentId = newIntentId();
    const id = digest(intentId);
    const expires = Date.now() + 60_000;
    const receipt = keys.seal(["m365:receipt:v1", id, lineage, mailbox, expires, clientId],
      { hash, right: op, status: "Completed", ...extra });
    sql.exec("INSERT INTO m365_effects(id,lineage,mailbox,expires,receipt) VALUES (?,?,?,?,?)",
      id, lineage, mailbox, expires, receipt);
    restart();
    for (const result of [await account.status(intentId), await account.propose(request, intentId)]) {
      assert.equal(result.status, "Accepted");
      assert.match(result.guidance, /older receipt cannot confirm.*original.*what was copied.*both folders in Outlook.*duplicate/);
      assert.doesNotMatch(JSON.stringify(result), /unchanged|metadata matched|new copy ID|NEW=|Completed/);
      assert.equal(Object.hasOwn(result, "id"), false);
    }
    assert.equal(row(intentId).receipt, receipt);
  }
  assert.equal(calls.length, 0);
});
