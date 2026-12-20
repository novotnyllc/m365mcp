import assert from "node:assert/strict";
import test from "node:test";
import { copy } from "@m365mcp/graph/src/changes/mail-actions.ts";
import { release } from "../src/release-selection.ts";
import { approvedChange } from "../src/approval-registrations.ts";
import { setup } from "./effect-fixture.mjs";

const op = "mail.copy";
const producers = ["mail.messages.targets", "mail.folders.targets", "mail.folders.get"];

for (const lost of [true, false]) {
  test("mail copy reviews both folder paths and preserves one " + (lost ? "uncertain" : "confirmed") + " receipt", async t => {
    const entry = release.changes.find(c => c.change === copy);
    assert.ok(entry);
    assert.throws(() => approvedChange({ ...copy }));
    const { f, calls, connect, preview, restart } = setup(t, release.reads.filter(r => producers.includes(r.right.id)), [entry]);
    const account = await connect(["mail.read", ...producers, op]);
    const message = {
      id: "SOURCE=", parentFolderId: "FROM=", subject: "Paper <quote>", isDraft: false, hasAttachments: true, categories: [], flag: null,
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
        if (lost) throw Error("response lost");
        return Response.json({ ...message, id: "NEW=", parentFolderId: folder.id, changeKey: "V2" }, { status: 201 });
      }
      const key = decodeURIComponent(path.split("/").at(-1));
      return Response.json(key === message.id ? message : folders[key]);
    };
    const messageId = (await account.read("mail.messages.targets")).items[0].id;
    const folderId = (await account.read("mail.folders.targets")).items[0].id;
    const destinationId = (await account.read("mail.folders.get", { folderId })).items[0].id;
    const request = { op, args: { messageId, destinationId } };
    await assert.rejects(account.propose({ op, args: { messageId, destinationId: folderId } }));
    const stale = await preview(await account.propose(request));
    folders["WORK="].displayName = "Changed";
    await f.consent(stale);
    const proposal = await account.propose(request);
    for (const [language, pattern] of [["en", /inline images/], ["es", /imágenes insertadas/], ["ja", /本文内の画像/]]) {
      const page = await preview(await account.propose(request, proposal.intentId), {}, language);
      const html = await page.clone().text();
      assert.match(html, pattern);
      assert.match(html, /Paper &lt;quote&gt;.*sender@example.test.*author@example.test.*Personal.*Archive.*Changed.*Archive/s);
      assert.doesNotMatch(html, /SOURCE=|THREAD=|TO=|private@example|ref_/);
      assert(calls.every(r => r.method === "GET"));
      if (language === "ja") await f.consent(page);
    }
    restart();
    assert.equal((await account.propose(request, proposal.intentId)).status, lost ? "Unknown" : "Completed");
    const writes = calls.filter(r => r.method !== "GET");
    assert.equal(writes.length, 1);
    assert.equal(writes[0].url, "https://graph.microsoft.com/v1.0/me/messages/SOURCE%3D/copy");
    assert.deepEqual(await writes[0].json(), { destinationId: folder.id });
  });
}
