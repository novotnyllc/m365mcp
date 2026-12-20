import assert from "node:assert/strict";
import test from "node:test";
import { fixture } from "@m365mcp/broker/test/flow.mjs";
import { searchOperation } from "@m365mcp/graph/src/search.ts";
import { extraReads } from "@m365mcp/graph/src/registry.ts";
import { calendarMemberLookup, pendingSharedCalendarReads, sharedCalendarReads } from "@m365mcp/graph/src/reads/calendar-shared.ts";
import { memberLookup as peopleMemberLookup, sharedPeopleReads } from "@m365mcp/graph/src/reads/people-shared.ts";
import { release } from "../src/release-selection.ts";
import { programSupported } from "../src/program-policy.ts";
import { calculations, selections } from "@m365mcp/graph/src/reads/excel.ts";
import { officeReads, rootSearch, textRange } from "@m365mcp/graph/src/reads/files.ts";
import { mailDeltaReads } from "@m365mcp/graph/src/reads/mail-delta.ts";
import { groupMailReads, groupMembership, groupDirectoryReads } from "@m365mcp/graph/src/reads/mail-groups.ts";
import { contactDetails } from "@m365mcp/graph/src/reads/people.ts";
import { profileReads, profileSelectors, profileVisibility } from "@m365mcp/graph/src/reads/people-profile.ts";
import { membershipPlans, personalActivity } from "@m365mcp/graph/src/reads/tasks.ts";
import { memberLookup, sharedInboxReads } from "@m365mcp/graph/src/reads/mail-shared.ts";
import { eventReadContracts } from "@m365mcp/graph/src/reads/meetings.ts";
import { actions } from "@m365mcp/graph/src/changes/mail-actions.ts";
import { removalRight } from "@m365mcp/graph/src/mail-effect-contracts.ts";
import { rights } from "@m365mcp/graph/src/catalog.ts";
import { choiceAssets, describeChoice, renderChoices, review } from "../src/consent.ts";
import { contentProjection } from "../src/content-policy.ts";
import { readChoices } from "../src/read-choices.ts";

const registered = readChoices(extraReads);
const byId = new Map(registered.map(r => [r.id, r]));
const pick = (...ids) => ids.map(id => {
  const right = byId.get(id);
  assert.ok(right, id);
  return right;
});
const context = { language: "en", selected: [], pending: [] };
const select = (choices, options) => renderChoices({}, choices, { ...context, ...options });

function configure(t, catalog, eligible = catalog, pending = []) {
  const f = fixture(t);
  t.after(() => f.db.db.close());
  const scopes = [...new Set(catalog.flatMap(r => r.scopes))];
  Object.assign(f.options, { rights: catalog, renderChoices, choiceAssets, describeChoice, review });
  Object.assign(f.tenant, { rights: eligible.map(r => r.id), reviewed: scopes, approved: scopes.filter(s => !pending.includes(s)) });
  f.restart();
  return f;
}

test("all registered reads retain exact authority and localized labels without enabling them", () => {
  assert.equal(registered.length, extraReads.length);
  assert.equal(readChoices([]).length, 0);
  assert.throws(() => readChoices([extraReads[0], extraReads[0]]), /ambiguous/);
  assert.throws(() => readChoices([{ ...extraReads[0] }]), /Uncompiled/);
  for (const { right, operation, references } of extraReads) {
    const { readChoice, ...authority } = byId.get(right.id);
    assert.deepEqual(authority, right);
    assert.equal(readChoice.topic, operation.topic);
    assert.deepEqual(right.requiresAny ?? [], Object.values(references?.consumes ?? {}).map(rule => rule.from));
    for (const language of ["en", "es", "ja"]) {
      const row = describeChoice(byId.get(right.id), language);
      assert.equal(row.label, operation.label[language]);
      assert.ok(row.description.trim().length > 0);
    }
  }
  const html = select([...rights, ...registered]);
  assert.equal(html.match(/name="right"/g)?.length, rights.length + registered.length);
  assert.equal(html.match(/data-access="read"/g)?.length, registered.filter(r => !r.readChoice.separate).length + 1);
  assert.ok(html.includes('data-access="individual" name="right" value="mail.send"'));
  assert.doesNotMatch(html, /<input\b[^>]*\schecked(?=[\s=/>])/i);
  assert.ok(!select(rights).includes('value="teams.joined"'));
});

test("approved alternatives stay explicit and hidden roots cannot appear in instructions", () => {
  const roots = pick("tasks.planner.assigned", "tasks.planner.myDay");
  const task = pick("tasks.planner.task");
  const restricted = select([roots[0], ...task]);
  assert.ok(restricted.includes("Select first · My Planner assignments"));
  for (const hidden of pick("tasks.planner.myDay", "tasks.planner.planTasks", "tasks.planner.bucketTasks")) {
    assert.ok(!restricted.includes(hidden.id) && !restricted.includes(hidden.label));
  }
  assert.ok(select([...roots, ...task]).includes("My Planner assignments or Planner My Day"));
  assert.ok(!select(task).includes('name="right"'));
  assert.ok(!select(pick("files.drive.item.children.list", "files.drives.list")).includes('value="files.drive.item.children.list"'));
  const mixed = select(pick("tasks.todo.lists", "tasks.todo.tasks", "tasks.planner.assigned"), { language: "ja" });
  assert.ok(mixed.includes("先に選択") && mixed.includes("To Do のリストとタスク") && mixed.includes("Planner のプランとタスク"));
});

test("folder-bound permissions retain message details in a group and require each protected source", () => {
  const chain = pick("mail.folders.targets", "mail.folders.get", "mail.folders.messages", "mail.folders.message");
  const attachments = pick("mail.attachments.inFolder")[0];
  for (const missing of chain.slice(0, 3)) {
    const html = select([...chain.filter(right => right !== missing), attachments]);
    assert.ok(!html.includes('value="mail.attachments.inFolder"'));
    assert.ok(!html.includes('value="mail.folders.message"'));
    assert.ok(!html.includes('value="mail.folders.messages"'));
  }
  for (const [language, subject, draft, category] of [
    ["en", "subject", "draft", "categories"], ["es", "asunto", "borrador", "categorías"], ["ja", "件名", "下書き", "分類項目"],
  ]) {
    const html = select([...chain, attachments], { language });
    assert.ok(html.includes('value="mail.attachments.inFolder"'));
    for (const row of chain.slice(2)) {
      const { description } = describeChoice(row, language);
      assert.ok(html.includes(description));
      assert.ok(description.includes(subject) && description.includes(draft));
      assert.equal(description.includes(category), row.id === "mail.folders.message");
    }
    assert.ok(!describeChoice(chain[1], language).description.includes(subject));
  }
});

test("delegated Inbox summary and detail remain separate from own mail and organization lookup", async t => {
  const chain = readChoices([memberLookup, ...sharedInboxReads]);
  const [lookup, inbox, summaries, detail] = chain;
  assert.deepEqual(lookup.scopes, ["User.Read.All"]);
  assert.ok(chain.slice(1).every(r => r.scopes.length === 1 && r.scopes[0] === "Mail.Read.Shared"));
  assert.ok(chain.every(r => r.readChoice.separate));
  for (const missing of chain.slice(0, -1)) {
    const html = select([...rights, ...chain.filter(r => r !== missing)]);
    assert.ok(!html.includes(`value="${detail.id}"`));
  }
  for (const language of ["en", "es", "ja"]) {
    const html = select([...rights, ...chain], { language, selected: ["mail.read"] });
    assert.match(describeChoice(lookup, language).description, /all user profiles|todos los perfiles|全ユーザー/);
    assert.match(describeChoice(inbox, language).description, /counts|total|総件数/);
    assert.match(describeChoice(summaries, language).description, /subjects|asuntos|件名/);
    assert.match(describeChoice(detail, language).description, /attachment|adjuntos|添付/);
    for (const row of chain) {
      assert.ok(html.includes(describeChoice(row, language).description));
      assert.ok(html.includes(`value="${row.id}"`) && !html.includes(`value="${row.id}" checked`));
    }
  }
  const f = configure(t, [...rights, ...chain]);
  const draft = await f.review(["mail.read", lookup.id, detail.id]);
  assert.ok((await draft.text()).includes('role="alert"'));
  const grant = await f.connect([lookup.id]);
  assert.deepEqual((await (await f.call(grant.access_token)).json()).rights, [lookup.id]);
});

test("incomplete drafts stay editable, never grant a producer and never cross an admin gate", async t => {
  const path = pick("teams.joined", "teams.channels", "teams.posts", "teams.replies");
  const f = configure(t, registered, path);
  const incomplete = await f.review(["teams.joined", "teams.posts", "teams.replies"]);
  assert.equal(incomplete.status, 200);
  const html = await incomplete.clone().text();
  assert.ok(html.includes('data-stage="choices"') && html.includes('role="alert"'));
  assert.ok(html.includes('value="teams.posts" checked') && !html.includes('value="teams.channels" checked'));
  assert.ok(!html.includes("teams.primaryChannel"));
  const complete = await f.consent(incomplete, path.map(r => r.id));
  assert.ok((await complete.text()).includes('data-stage="review"'));
  f.tenant.approved = f.tenant.approved.filter(s => !path[1].scopes.includes(s));
  f.restart();
  const pending = await f.choices();
  const page = await pending.clone().text();
  assert.ok(page.includes("administrator approval"));
  assert.ok(!page.includes('value="teams.posts"') && !page.includes('value="teams.channels"'));
  assert.equal((await f.consent(pending, path.map(r => r.id))).status, 400);
});

test("large selection travels as right IDs alone within the broker form limit", async t => {
  const synthetic = Array.from({ length: 1000 }, (_, i) => ({
    ...rights[0], id: "tasks.todo.synthetic.read." + i, label: "Example read " + i,
  }));
  const catalog = [...registered, ...synthetic];
  const f = configure(t, catalog);
  const selected = catalog.map(r => r.id);
  const body = new URLSearchParams([["csrf", "x".repeat(43)], ["decision", "allow"], ...selected.map(id => ["right", id])]);
  assert.ok(Buffer.byteLength(body.toString()) < 65536);
  const result = await f.review(selected);
  assert.equal(result.status, 200);
  const html = await result.text();
  assert.ok(html.includes('data-stage="review"') && html.includes("Example read 999"));
});

test("organization-wide permissions require separate consent even beside ordinary profile reads", async t => {
  const separate = pick("people.reporting.manager", "people.reporting.directReports");
  const catalog = [...pick("people.profile.photo"), ...separate];
  const f = configure(t, catalog);
  for (const [language, broader] of [["en", "broader permissions"], ["es", "permisos más amplios"], ["ja", "広範な権限"]]) {
    const choices = select(catalog, { language });
    for (const right of separate) {
      assert.ok(choices.includes(`data-access="individual" name="right" value="${right.id}"`));
    }
    assert.doesNotMatch(choices, /<input\b[^>]*\schecked(?=[\s=/>])/i);
    assert.ok(!choices.includes(broader));
    assert.match(describeChoice(separate[0], language).description, /all user profiles|toda la organización|組織全体/);
    const [photo] = pick("people.profile.image");
    assert.ok(!review([photo], [], language).disclosure.includes(broader));
    assert.notEqual(describeChoice(separate[0], language).description, describeChoice(separate[1], language).description);
    const only = review([catalog[0]], [], language);
    assert.ok(!only.disclosure.includes(broader));
    const page = await f.consent(await f.choices(), [separate[0].id], "allow", { "Accept-Language": language });
    const html = await page.text();
    assert.ok(html.includes(review([separate[0]], [], language).disclosure));
    assert.ok(html.includes(describeChoice(separate[0], language).description));
    assert.ok(!html.includes(describeChoice(separate[1], language).label));
  }
  const grant = await f.connect([separate[0].id]);
  const { rights } = await (await f.call(grant.access_token)).json();
  assert.deepEqual(rights, [separate[0].id]);
});

test("workbook sessions require an explicit choice and independently selected file access", async t => {
  const workbook = pick("excel.worksheets.list", "excel.tables.list", "excel.names.list");
  const files = pick("files.drives.list", "files.drive.root.children.list");
  const catalog = [...files, ...workbook];
  assert.ok(!select(workbook).includes("excel.worksheets.list"));
  assert.ok(!select([files[0], ...workbook]).includes("excel.worksheets.list"));
  for (const [language, impact] of [["en", "never saves"], ["es", "sin guardar"], ["ja", "保存せず"]]) {
    const html = select(catalog, { language });
    assert.ok(html.includes(impact) && html.includes("Files.ReadWrite"));
    for (const right of workbook) {
      const input = html.split(`value="${right.id}"`)[0].split("<input").at(-1);
      assert.ok(input.includes('data-access="individual" data-needs='));
      const row = describeChoice(right, language);
      assert.ok(row.description.includes(impact) && row.description.includes("Files.ReadWrite"));
    }
    assert.ok(!html.includes("files.drive.item.children.list"));
  }
  const f = configure(t, catalog);
  const incomplete = await f.review([workbook[0].id]);
  assert.ok((await incomplete.text()).includes('data-stage="choices"'));
  const ids = [...files, workbook[0]].map(r => r.id);
  const grant = await f.connect(ids);
  const { rights } = await (await f.call(grant.access_token)).json();
  assert.deepEqual(rights, ids);
});
test("unsubscribe needs a message reference, reading, sending and removal as four distinct selections", async t => {
  const [recall, unsubscribe, bulk] = actions.map(action => action.right);
  const [target, folder] = pick("mail.messages.targets", "mail.folders.targets");
  const required = [target, ...rights.filter(r => ["mail.read", "mail.send"].includes(r.id)), removalRight];
  const catalog = [...rights, target, folder, removalRight, unsubscribe, recall, bulk];
  const f = configure(t, catalog);
  for (const language of ["en", "es", "ja"]) {
    const html = select(catalog, { language });
    const row = html.split('value="mail.unsubscribe"')[1].split("</label>")[0];
    for (const prerequisite of required) assert.ok(row.includes(describeChoice(prerequisite, language).label));
    for (const right of [recall, unsubscribe, bulk, removalRight]) {
      const input = html.split(`value="${right.id}"`)[0].split("<input").at(-1);
      assert.ok(input.includes('data-access="individual"'));
      assert.ok(html.includes(describeChoice(right, language).description));
      if (language !== "en") assert.notEqual(describeChoice(right, language).description, describeChoice(right, "en").description);
    }
  }
  const ids = [...required.map(r => r.id), unsubscribe.id];
  for (const right of required) {
    const hidden = select(catalog.filter(r => r !== right));
    assert.ok(!hidden.includes('value="mail.unsubscribe"'));
    const incomplete = await f.review([...ids.filter(id => id !== right.id), "mail.move"]);
    assert.equal(incomplete.status, 200);
    const draft = await incomplete.text();
    assert.ok(draft.includes('data-stage="choices"') && draft.includes('role="alert"'));
    assert.ok(draft.includes('value="mail.unsubscribe" checked') && !draft.includes(`value="${right.id}" checked`));
  }
  const grant = await f.connect(ids);
  const result = await (await f.call(grant.access_token)).json();
  assert.deepEqual(result.rights.sort(), ids.sort());
});

test("drive search requires its own choice and explains the limits of the metadata returned", async t => {
  const [search] = readChoices([rootSearch]);
  const browse = pick("files.drives.list", "files.drive.root.children.list");
  assert.ok(!select([search]).includes('name="right"'));
  assert.equal(search.readChoice.separate, true);
  assert.equal(search.readChoice.content, false);
  const options = [...browse, search];
  for (const [language, warning, metadata] of [
    ["en", "name-only", "metadata"], ["es", "más que el nombre", "metadatos"], ["ja", "名前以外", "メタデータ"],
  ]) {
    const html = select(options, { language, selected: browse.map(r => r.id) });
    assert.match(html, /data-access="individual"[^>]*name="right" value="files\.drive\.root\.search"/);
    assert.ok(!html.includes('value="files.drive.root.search" checked'));
    const { description } = describeChoice(search, language);
    assert.ok(html.includes(description) && description.includes(warning) && description.includes(metadata));
  }
  const f = configure(t, options);
  const ids = browse.map(r => r.id);
  const grant = await f.connect(ids);
  assert.deepEqual((await (await f.call(grant.access_token)).json()).rights.sort(), ids.sort());
});

test("file browsing never opts into byte ranges or any saved Office format", async t => {
  const roots = pick("files.drives.list", "files.drive.root.children.list");
  const contracts = [textRange, ...officeReads];
  const individual = readChoices(contracts);
  assert.deepEqual(individual.map(r => r.id), [
    "files.textRange", "files.document.docx", "files.document.pptx", "files.document.xlsx",
  ]);
  assert.ok(!select(individual).includes('name="right"'));
  const options = [...roots, ...individual];
  for (const language of ["en", "es", "ja"]) {
    const html = select(options, { language, selected: roots.map(r => r.id) });
    for (const [i, row] of individual.entries()) {
      const { operation } = contracts[i];
      assert.ok(row.readChoice.separate);
      assert.ok(html.split("<input").some(input => input.startsWith(' type="checkbox"') &&
        input.includes(`name="right" value="${row.id}"`) && input.includes('data-access="individual"')));
      assert.ok(!html.includes(`value="${row.id}" checked`));
      const { label, description } = describeChoice(row, language);
      assert.equal(label, operation.label[language]);
      assert.notEqual(description, describeChoice(roots[1], language).description);
      if (i !== 0) {
        assert.match(description, /Formatting can hide|formato puede ocultar|書式によって非表示/);
        assert.equal(description.match(/untrusted|confianza|信頼/g)?.length, 1);
      }
      assert.deepEqual(Object.keys(operation.args.properties).sort(),
        i === 0 ? ["driveId", "driveItemId", "length", "offset"] : ["driveId", "driveItemId"]);
      assert.match(operation.result, i === 0 ? /base64/ : /truncated/);
    }
  }
  const f = configure(t, options);
  const one = await f.review([...roots, individual[1]].map(r => r.id));
  const page = await one.text();
  assert.ok(page.includes('data-stage="review"') && page.includes("Read Word document"));
  assert.ok(!page.includes("PowerPoint") && !page.includes("Excel") && !page.includes("Download text range"));
});

test("directory, transcript speakers and JPEG content need individual permission beyond metadata", () => {
  const choices = pick("people.directory.lookup", "people.profile.image", "people.contacts.image",
    "people.contacts.folderImage", "meetings.transcripts.content");
  const metadata = registered.filter(r => !r.readChoice.separate);
  assert.ok(!select(choices).includes('value="meetings.transcripts.content"'));
  for (const language of ["en", "es", "ja"]) {
    const html = select(registered, { language, selected: metadata.map(r => r.id) });
    for (const right of choices) {
      assert.ok(right.readChoice.separate);
      assert.ok(html.includes(`value="${right.id}"`) && !html.includes(`value="${right.id}" checked`));
      const { description } = describeChoice(right, language);
      if (right.id === "people.directory.lookup") assert.match(description, /organization|organización|組織/);
      else if (right.id === "meetings.transcripts.content") assert.match(description, /speaker|oradores|発言者/);
      else {
        assert.match(description, /JPEG/);
        assert.match(description, /not decoded|sin decodificar|デコードせず/);
        assert.match(description, /untrusted|no confiables|安全性は保証されません/);
      }
    }
  }
});

test("mixed workbook cells require exact reviewed fields and separate content selection", () => {
  const values = JSON.stringify({ values: [["cell"]] });
  assert.throws(() => contentProjection("excel.table.rows.list", values), /Separate/);
  assert.equal(contentProjection("excel.table.rows.list", values, true), true);
  assert.throws(() => contentProjection("excel.table.rows.list", "{}", true), /projection changed/);
  assert.throws(() => contentProjection("excel.table.rows.list", '{"values":[["string"]]}', true), /Unreviewed/);
  assert.throws(() => contentProjection("excel.table.get", '{"name":[["cell"]]}', true), /Unreviewed/);
  assert.throws(() => contentProjection("excel.table.range.get", values, true), /projection changed/);
});

test("worksheet and table permission never implies access to cell contents", async t => {
  const roots = pick("files.drives.list", "files.drive.root.children.list", "excel.worksheets.list", "excel.tables.list");
  const rows = readChoices(selections);
  const catalog = [...roots, ...rows];
  const ids = roots.map(r => r.id);
  assert.equal(rows.length, 19);
  assert.equal(rows.filter(r => r.readChoice.content).length, 7);
  assert.ok(!select(rows).includes("excel.table.rows.list"));
  for (const language of ["en", "es", "ja"]) {
    const html = select(catalog, { language, selected: ids });
    for (const right of rows) {
      const { description } = describeChoice(right, language);
      assert.ok(right.readChoice.separate);
      assert.match(description, /Files\.ReadWrite/);
      assert.ok(html.includes(`value="${right.id}"`) && !html.includes(`value="${right.id}" checked`));
      if (right.readChoice.content) {
        assert.match(description, /untrusted|confianza|信頼/);
        assert.match(description, /single result|resultado|1 回/);
        if (right.id !== "excel.table.rows.list") assert.match(description, /formulas|fórmulas|数式/);
      }
    }
  }
  const f = configure(t, catalog);
  const grant = await f.connect([...ids, "excel.range.font.get"]);
  const { rights } = await (await f.call(grant.access_token)).json();
  assert.deepEqual(rights, [...ids, "excel.range.font.get"]);
});

test("a large Excel series shares one explanation but keeps a separate checkbox per calculation", () => {
  const roots = pick("files.drives.list", "files.drive.root.children.list");
  const rows = readChoices(calculations);
  const catalog = [...roots, ...rows];
  assert.equal(rows.length, 116);
  for (const language of ["en", "es", "ja"]) {
    const html = select(catalog, { language });
    const series = html.match(/<details class="pick-series">([\s\S]+?)<\/details>/)?.[1];
    assert.ok(series?.includes("(116)") && series.includes("Files.ReadWrite"));
    assert.equal(series.match(/data-series-needs=/g)?.length, 1);
    assert.equal(series.match(/class="pick-required"/g)?.length, 2);
    assert.ok(html.includes("data-go"));
    assert.match(html, /<input type="text" role="searchbox" inputmode="search" data-search [^>]+>/);
    assert.doesNotMatch(html.match(/<input type="text" role="searchbox"[^>]+>/)[0], / name=/);
    assert.ok(!select(roots).includes("data-search"));
    assert.equal(series.match(/data-access="individual"/g)?.length, rows.length);
    assert.equal(series.match(/aria-describedby="pick-impact-excel.functions"/g)?.length, rows.length);
    assert.ok(!series.includes(" checked") && !series.includes("data-preset"));
    const restored = select(catalog, { language, selected: [...roots, rows[0]].map(r => r.id) });
    assert.ok(restored.includes('<details class="pick-series" open>'));
    assert.equal(restored.match(/value="excel\.functions\.[^"]+" checked/g)?.length, 1);
  }
  assert.ok(!select(rows).includes("excel.functions."));
});

test("shared notebooks and private page text require separate, matching producer chains", () => {
  const shared = registered.filter(r => r.id.startsWith("onenote.shared"));
  const personal = registered.filter(r => r.id.startsWith("onenote.") && r.scopes.includes("Notes.Read"));
  const [text] = pick("onenote.text");
  assert.ok(shared.length && shared.every(r => r.readChoice.separate && r.scopes.includes("Notes.Read.All")));
  assert.ok(text.readChoice.separate);
  assert.ok(!select([...shared, text]).includes('value="onenote.text"'));
  assert.ok(!select([...personal, ...pick("onenote.sharedPage")]).includes('value="onenote.sharedPage"'));
  for (const language of ["en", "es", "ja"]) {
    const html = select([...personal, ...shared], { language, selected: personal.filter(r => r !== text).map(r => r.id) });
    assert.ok(html.includes('value="onenote.text"') && !html.includes('value="onenote.text" checked'));
    assert.ok(html.includes('value="onenote.sharedPage"') && !html.includes('value="onenote.sharedPage" checked'));
    assert.match(describeChoice(text, language).description, /links|enlaces|リンク/i);
  }
});

test("shared OneNote metadata and personal page text never enable shared page text", async t => {
  const path = pick("onenote.sharedNotebooks", "onenote.sharedNotebookSections", "onenote.sharedPages");
  const [shared] = pick("onenote.sharedText");
  const personal = registered.filter(r => r.id.startsWith("onenote.") && r.scopes.includes("Notes.Read"));
  const choices = [...path, ...personal, shared];
  assert.deepEqual(shared.requiresAny, [["onenote.sharedPages"]]);
  for (const missing of path) {
    assert.ok(!select(choices.filter(r => r !== missing)).includes('value="onenote.sharedText"'));
  }
  const ids = choices.filter(r => r !== shared).map(r => r.id);
  for (const language of ["en", "es", "ja"]) {
    const html = select(choices, { language, selected: ids });
    assert.match(html, /data-access="individual"[^>]*name="right" value="onenote\.sharedText"/);
    assert.ok(!html.includes('value="onenote.sharedText" checked'));
    const { description } = describeChoice(shared, language);
    assert.match(description, /shared|compartido|共有/);
    assert.match(description, /links|enlaces|リンク/i);
    assert.ok(html.includes(description));
  }
  const f = configure(t, choices);
  const grant = await f.connect(ids);
  assert.deepEqual((await (await f.call(grant.access_token)).json()).rights.sort(), ids.sort());
});

test("a chat topic is a separate decision from chats, rosters and inline metadata", () => {
  const [topic] = pick("teams.chat");
  const hosted = pick("teams.chatHosted", "teams.postHosted", "teams.replyHosted");
  const metadata = registered.filter(r => r.id.startsWith("teams.") && !r.readChoice.separate);
  assert.ok(topic.readChoice.content && topic.readChoice.separate);
  assert.ok(!select([topic]).includes('value="teams.chat"'));
  for (const language of ["en", "es", "ja"]) {
    const html = select([...metadata, topic], { language, selected: metadata.map(r => r.id) });
    assert.ok(!html.includes('value="teams.chat" checked'));
    const { description } = describeChoice(topic, language);
    assert.match(description, /topic|tema|トピック/);
    assert.match(description, /untrusted|confianza|信頼/);
    assert.ok(html.includes(description));
    for (const row of hosted) {
      const detail = describeChoice(row, language).description;
      assert.match(detail, /links|enlaces|リンク/);
      assert.doesNotMatch(detail, /content types|tipos de contenido|種類/);
      assert.ok(html.includes(detail));
    }
  }
});

test("Teams rosters and message lists do not authorize presence or any of the three message bodies", async t => {
  const options = registered.filter(r => r.id.startsWith("teams."));
  const metadata = options.filter(r => !r.readChoice.separate);
  const ids = metadata.map(r => r.id);
  const messages = pick("teams.chatMessage", "teams.post", "teams.reply");
  const [presence] = pick("teams.memberPresence");
  assert.deepEqual(presence.scopes, ["Presence.Read.All"]);
  assert.deepEqual(presence.requiresAny, [["teams.chatMember"]]);
  assert.ok(!select(options.filter(r => r.id !== "teams.chatMembers")).includes('value="teams.memberPresence"'));
  for (const language of ["en", "es", "ja"]) {
    const html = select(options, { language, selected: ids });
    for (const row of [presence, ...messages]) {
      assert.ok(row.readChoice.separate);
      assert.ok(html.includes(`value="${row.id}"`) && !html.includes(`value="${row.id}" checked`));
      const { description } = describeChoice(row, language);
      assert.ok(html.includes(description));
      if (row === presence) assert.match(description, /organization|organización|組織/);
      else {
        assert.ok(row.readChoice.content);
        assert.match(description, /mentions|menciones|メンション/);
        assert.match(description, /attachment|adjuntos|添付/);
        assert.match(description, /untrusted|confianza|信頼/);
      }
    }
  }
  const f = configure(t, options);
  const grant = await f.connect(ids);
  assert.deepEqual((await (await f.call(grant.access_token)).json()).rights.sort(), ids.sort());
});

test("Teams tab settings remain outside the two separate tab reference options", () => {
  const tabs = pick("teams.chatTabs", "teams.channelTabs");
  const chatViews = pick("teams.chatViews", "teams.chat", "teams.pinnedMessages", ...tabs.map(row => row.id));
  const viewsOnly = select(chatViews);
  assert.ok(viewsOnly.includes('value="teams.chat"'));
  assert.ok(!viewsOnly.includes('value="teams.pinnedMessages"') && !viewsOnly.includes('value="teams.chatTabs"'));
  for (const language of ["en", "es", "ja"]) {
    const html = select(registered, { language, selected: ["teams.joined", "teams.channels", "teams.chats"] });
    for (const right of tabs) {
      assert.ok(right.readChoice.separate && right.scopes.includes("TeamsTab.Read.All"));
      assert.ok(html.includes(`value="${right.id}"`) && !html.includes(`value="${right.id}" checked`));
      const { description } = describeChoice(right, language);
      assert.match(description, /settings|configuraciones|設定/);
      assert.match(description, /protected references|referencias protegidas|保護された参照/);
      assert.ok(html.includes(description));
    }
  }
});

test("organization places are independent of calendars, groups and event attachment metadata", () => {
  const rooms = pick("calendar.places.rooms", "calendar.places.roomLists", "calendar.places.workspaces");
  const attachments = pick("calendar.personal.attachments", "calendar.personal.namedAttachments", "calendar.groups.attachments");
  const options = registered.filter(r => r.id.startsWith("calendar."));
  assert.ok(rooms.every(r => r.readChoice.separate && r.scopes.includes("Place.Read.All")));
  for (const language of ["en", "es", "ja"]) {
    const html = select(options, { language, selected: options.filter(r => !r.readChoice.separate).map(r => r.id) });
    for (const row of rooms) {
      assert.ok(html.includes(`value="${row.id}"`) && !html.includes(`value="${row.id}" checked`));
      const { description } = describeChoice(row, language);
      assert.match(description, /organization|organización|組織/);
      assert.equal(/wheelchair|silla de ruedas|車いす/.test(description), row.id !== "calendar.places.roomLists");
    }
    for (const row of attachments) assert.match(describeChoice(row, language).description, /contents are omitted|No se incluye el contenido|内容は取得しません/);
  }
});

test("work profile browsing does not opt into personal phone numbers or email addresses", () => {
  const contacts = pick("people.profile.phones", "people.profile.emails");
  const profile = registered.filter(r => r.id.startsWith("people.profile."));
  const selected = profile.filter(r => !r.readChoice.separate).map(r => r.id);
  for (const language of ["en", "es", "ja"]) {
    const html = select(profile, { language, selected });
    for (const option of contacts) {
      assert.ok(option.readChoice.separate && !html.includes(`value="${option.id}" checked`));
      const { description } = describeChoice(option, language);
      assert.ok(html.includes(description));
      assert.match(description, /personal|個人用/);
    }
  }
  assert.throws(() => contentProjection("people.profile.names", '{"address":"string"}'), /Unreviewed/);
});

test("site search and a list item's title remain separate from structural reads", () => {
  const [search, title] = pick("sharepoint.sites.search", "sharepoint.items.title");
  const site = registered.filter(r => r.id.startsWith("sharepoint."));
  const selected = site.filter(r => !r.readChoice.separate).map(r => r.id);
  assert.ok(search.readChoice.separate && title.readChoice.separate && title.readChoice.content);
  assert.ok(!select([search, title]).includes('value="sharepoint.items.title"'));
  for (const language of ["en", "es", "ja"]) {
    const html = select(site, { language, selected });
    for (const right of [search, title]) {
      assert.ok(html.includes(`value="${right.id}"`) && !html.includes(`value="${right.id}" checked`));
      assert.ok(html.includes(describeChoice(right, language).description));
    }
    assert.match(describeChoice(title, language).description, /untrusted|confianza|信頼/);
  }
});

test("shared calendar flags, SharePoint column choices and web part titles require specific access", () => {
  const [calendar] = pick("calendar.shared.calendars");
  const columns = pick("sharepoint.columns.siteColumn", "sharepoint.columns.listColumn",
    "sharepoint.columns.siteTypeColumn", "sharepoint.columns.listTypeColumn");
  const parts = pick("sharepoint.pages.parts", "sharepoint.pages.part", "sharepoint.pages.columnParts", "sharepoint.pages.verticalParts");
  const selected = registered.filter(r => !r.readChoice.separate).map(r => r.id);
  for (const right of [calendar, ...columns]) assert.equal(right.revision, "2");
  for (const language of ["en", "es", "ja"]) {
    const html = select(registered, { language, selected });
    for (const right of [calendar, ...columns, ...parts]) {
      assert.ok(right.readChoice.separate);
      assert.ok(html.includes(`value="${right.id}"`) && !html.includes(`value="${right.id}" checked`));
      const { description } = describeChoice(right, language);
      if (right === calendar) {
        assert.match(description, /private|privados|非公開/);
        assert.match(description, /edit|edición|編集/);
        assert.match(description, /No events|No se leen|変更は行いません/);
      } else {
        assert.match(description, /untrusted|confianza|信頼/);
        assert.match(description, columns.includes(right) ? /choices|opciones|選択肢/ : /title|títulos|タイトル/);
      }
    }
  }
});

test("organizer and co-organizer meeting permissions preserve every separate attendance and registration choice", () => {
  const rows = readChoices(eventReadContracts);
  assert.equal(rows.length, 22);
  for (const language of ["en", "es", "ja"]) {
    const html = select(rows, { language });
    assert.doesNotMatch(html, /data-preset=|<input\b[^>]*\schecked(?=[\s=/>])/i);
    for (const right of rows) {
      assert.ok(right.readChoice.separate);
      assert.equal(right.readChoice.topic, "meetings.events");
      assert.equal(right.readChoice.content, right.id.endsWith(".registrationQuestions"));
      assert.ok(html.includes(`value="${right.id}"`));
      assert.deepEqual(right.scopes, [right.id.includes(".attendance") ? "OnlineMeetingArtifact.Read.All" : "VirtualEvent.Read"]);
      const { description } = describeChoice(right, language);
      if (right.readChoice.content) assert.match(description, /untrusted|confianza|信頼/);
      if (right.id.endsWith(".attendanceRecords")) assert.match(description, /display name|nombres|参加者名/);
    }
  }
  const withoutRoles = rows.filter(r => !r.id.endsWith(".organizer") && !r.id.endsWith(".coOrganizer"));
  assert.doesNotMatch(select(withoutRoles), /name="right"/);
});

test("site terminology requires both its own selection and a visible site lookup", () => {
  const terms = registered.filter(r => r.readChoice.topic === "sharepoint.taxonomy");
  assert.ok(terms.length >= 4 && terms.every(r => r.readChoice.separate && r.scopes.includes("TermStore.Read.All")));
  assert.ok(!select(terms).includes('name="right"'));
  const html = select(registered, { selected: ["sharepoint.sites.root"] });
  const summary = html.match(/<details class="pick-topic"><summary>Check site terminology[\s\S]+?<\/details>/)?.[0];
  assert.ok(summary && !summary.includes("data-preset"));
  for (const term of terms) {
    assert.ok(summary.includes(`value="${term.id}"`) && !summary.includes(`value="${term.id}" checked`));
    assert.ok(summary.includes(describeChoice(term, "en").description));
  }
  const partial = select(registered, { selected: ["sharepoint.sites.root", terms[0].id] });
  assert.ok(partial.includes('<details class="pick-topic" open><summary>Check site terminology'));
  const replaced = select(registered, { prior: [terms[0].id] });
  assert.ok(replaced.includes('<details class="pick-topic" open><summary>Check site terminology'));
});

test("every projected string is classified and content needs an independent decision", () => {
  assert.ok(!registered.some(r => r.id === "files.textDownload"));
  const body = pick("tasks.planner.details", "tasks.planner.comments", "onenote.text", "onenote.sharedText", "meetings.transcripts.content");
  const metadata = registered.filter(r => !r.readChoice.separate);
  for (const language of ["en", "es", "ja"]) {
    const html = select(registered, { language, selected: metadata.map(r => r.id) });
    for (const right of body) {
      assert.ok(right.readChoice.content && right.readChoice.separate);
      assert.ok(html.includes(`value="${right.id}"`) && !html.includes(`value="${right.id}" checked`));
      const { description } = describeChoice(right, language);
      assert.match(description, /untrusted|confianza|信頼/);
    }
  }
  for (const { right, transport } of extraReads) {
    const { readChoice } = byId.get(right.id);
    assert.equal(contentProjection(right.id, transport.projection, readChoice.separate), readChoice.content);
    if (readChoice.content) assert.throws(() => contentProjection(right.id, transport.projection), /Separate/);
    const expanded = { ...JSON.parse(transport.projection), nested: [{ note: { nullable: "string" } }] };
    assert.throws(() => contentProjection(right.id, JSON.stringify(expanded), true), /Unreviewed/);
  }
});

test("additional Planner roots and descendants stay independent of existing presets", () => {
  const actions = pick(...["groupPlans", "channelPlans", "groupPlanDelta", "unifiedPlans", "unifiedAssigned",
    "unifiedGroupPlans", "unifiedChannelPlans", "unifiedPlan", "unifiedBuckets", "unifiedTasks", "unifiedTask"]
    .map(name => "tasks.planner." + name));
  for (const row of actions) {
    assert.equal(row.readChoice.separate, true);
    assert.equal(new Set(["en", "es", "ja"].map(language => describeChoice(row, language).description)).size, 3);
  }
});

test("To Do reference and program approvals retire on upgrade and rollback without removing parent reads", async t => {
  const list = "tasks.todo.references";
  const detail = "tasks.todo.reference";
  const programs = "tasks.todo.programs";
  const previous = new Map([[list, "2"], [detail, "1"], [programs, "SUn_HyFHeJ4F76vqMUUPuwoooeZnFkCldaipqwh52_w"]]);
  const retained = ["tasks.todo.lists", "tasks.todo.tasks"];
  const ids = [...retained, ...previous.keys()];
  const program = release.programRights.find(r => r.id === programs);
  const current = [...pick(...program.requiresAny[0]), program];
  function older(...stale) {
    return current.map(r => stale.includes(r.id) ? { ...r, revision: previous.get(r.id) } : r);
  }
  const prior = older(...previous.keys());
  const searchable = rights => searchOperation({ rights, recheck() {} }, release.reads).sources.some(s => s.op === list);
  assert.equal(searchable(current), true);
  assert.equal(searchable(older(list)), false);
  assert.equal(searchable(older(programs)), true);
  for (const op of [list, detail]) {
    assert.equal(release.canRead({ rights: current }, op), true);
    assert.equal(release.canRead({ rights: older(list) }, op), false);
    assert.equal(release.allowedPrograms({ rights: current }).has(op), true);
    for (const stale of new Set([list, programs, op])) assert.equal(release.allowedPrograms({ rights: older(stale) }).has(op), false);
  }
  assert.equal(release.canRead({ rights: older(detail) }, detail), false);
  const f = configure(t, prior);
  const inspect = async grant => (await (await f.call(grant.access_token)).json()).rights.sort();
  const restart = catalog => {
    f.options.rights = catalog;
    f.restart();
  };
  const original = await f.connect(ids);
  assert.deepEqual(await inspect(original), ids.toSorted());
  restart(current);
  assert.deepEqual(await inspect(original), retained);
  const fresh = await f.connect(ids);
  assert.deepEqual(await inspect(fresh), ids.toSorted());
  for (const catalog of [prior, current]) {
    restart(catalog);
    for (const grant of [original, fresh]) {
      const allowed = await inspect(grant);
      assert.deepEqual(allowed, retained);
      const rights = catalog.filter(r => allowed.includes(r.id));
      assert.equal(searchable(rights), false);
      assert.equal(release.allowedPrograms({ rights }).size, 0);
    }
  }
});

test("adding new Planner sources retires all four old descendant grants, including on rollback", async t => {
  const oldLimits = new Map([
    ["tasks.planner.unifiedPlan", "fslim4HxM1tlvUlmfy1YViDDWSa1xZimRI7_etZVdqw"],
    ["tasks.planner.unifiedBuckets", "G4Ang2Hc-2QIGt4UpR9gS6Z9Vo4-b8tDIjH2Jd4PjgE"],
    ["tasks.planner.unifiedTasks", "MeshywVwfa5QQOKde-eEeUcArO8DZlHdHZHst--q10U"],
    ["tasks.planner.unifiedTask", "OndT-tgHvmmJ5t6TjnqL5jtHpLhUUi7DbhEUy32X-5E"],
  ]);
  const roots = ["teams.joined", "tasks.planner.unifiedGroupPlans"];
  const ids = [...roots, ...oldLimits.keys()];
  const added = ["tasks.planner.unifiedAssigned", "tasks.planner.unifiedPlans"];
  const current = pick(...ids, "teams.channels", "teams.primaryChannel", "tasks.planner.unifiedChannelPlans", ...added);
  // Keep the original source active to isolate each consumer's alternate-source change.
  const prior = current.filter(r => !added.includes(r.id)).map(r => oldLimits.has(r.id) ? {
    ...r, limits: oldLimits.get(r.id), requiresAny: r.requiresAny.map(group => group.filter(id => !added.includes(id))),
  } : r);
  const f = configure(t, prior);
  const grant = await f.connect(ids);
  const inspect = async () => (await (await f.call(grant.access_token)).json()).rights.sort();
  assert.deepEqual(await inspect(), ids.toSorted());
  for (const catalog of [current, prior]) {
    f.options.rights = catalog;
    f.tenant.rights = catalog.map(r => r.id);
    f.restart();
    assert.deepEqual(await inspect(), roots.toSorted());
  }
});

test("delegated calendar and people permissions require their own member and resource checks", async t => {
  const contracts = [calendarMemberLookup, ...sharedCalendarReads, ...pendingSharedCalendarReads, peopleMemberLookup, ...sharedPeopleReads];
  assert.ok(!contracts.some(programSupported));
  const choices = readChoices(contracts);
  const ids = [calendarMemberLookup.right.id, peopleMemberLookup.right.id];
  for (const language of ["en", "es", "ja"]) {
    const html = select(choices, { language, selected: ids });
    for (const row of choices) {
      const { label, description } = describeChoice(row, language);
      assert.ok(row.readChoice.separate, row.id);
      assert.ok(html.includes(label) && html.includes(description), row.id);
      if (!ids.includes(row.id)) assert.ok(!html.includes(`value="${row.id}" checked`));
      if (language !== "en") assert.notEqual(description, row.description);
      if (ids.includes(row.id)) assert.match(description, /all user profiles|todos los perfiles|全員のプロフィール/);
      if (row.id.startsWith("calendar.shared.event")) assert.match(description, /confidential|confidenciales|社外秘/);
      if (pendingSharedCalendarReads.some(r => r.right.id === row.id)) {
        assert.match(description, /31.*(?:confidential|confidenciales|社外秘)/);
        assert.deepEqual(row.scopes, ["Calendars.Read.Shared"]);
      }
      if (row.id === "people.colleague.photo") {
        assert.match(description, /dimensions|dimensiones|縦横/);
        assert.match(description, /administrator|administrador|管理者/i);
      }
    }
  }
  const f = configure(t, choices);
  for (const denied of [
    [ids[0], "people.colleague.manager"], [ids[1], "calendar.shared.primary"],
    [...ids, "calendar.shared.event"], [...ids, "people.shared.contact"],
    [ids[0], "calendar.shared.view"], [ids[0], "calendar.shared.primary", "calendar.shared.instances"],
  ]) {
    const draft = await f.review(denied);
    assert.ok((await draft.text()).includes('role="alert"'));
  }
  const grant = await f.connect(ids);
  assert.deepEqual((await (await f.call(grant.access_token)).json()).rights.sort(), ids.toSorted());
});

test("group mail and Planner history require explicit consent with direct membership and separate administrator gates", async t => {
  const contracts = [groupMembership, ...groupMailReads, personalActivity, membershipPlans];
  assert.equal(contracts.length, 14);
  assert.ok(!contracts.some(programSupported));
  const choices = readChoices(contracts);
  for (const language of ["en", "es", "ja"]) {
    const html = select(choices, { language });
    assert.doesNotMatch(html, /data-preset=|<input\b[^>]*\schecked(?=[\s=/>])/i);
    for (const row of choices) {
      assert.ok(row.readChoice.separate);
      const { description } = describeChoice(row, language);
      assert.ok(html.includes(description), row.id);
      if (row === choices[0]) assert.match(description, /directly|directamente|直接/);
      if (row.id.startsWith("mail.groups.")) assert.match(description, /administrator|administrador|管理者/i);
      if (row.scopes.includes("Group-Conversation.Read.All")) {
        assert.match(description, /broader|más amplio|幅広い/);
        if (row.readChoice.content) assert.match(description, /untrusted|confianza|信頼/);
      }
      if (row.id === personalActivity.right.id) assert.match(description, /24/);
    }
  }
  const member = groupMembership.right.id;
  const first = "mail.groups.conversations";
  const f = configure(t, choices);
  for (const ids of [[first], [membershipPlans.right.id], [member, first, "mail.groups.posts"]]) {
    assert.match(await (await f.review(ids)).text(), /role="alert"/);
  }
  const grant = await f.connect([member]);
  assert.deepEqual((await (await f.call(grant.access_token)).json()).rights, [member]);
  f.tenant.approved = f.tenant.approved.filter(scope => scope !== "GroupMember.Read.All");
  f.restart();
  const page = await f.choices();
  const html = await page.clone().text();
  assert.doesNotMatch(html, /value="mail\.groups\.|value="tasks.planner.membershipPlans"/);
  assert.ok(html.includes('value="tasks.planner.personalActivity"'));
  assert.equal((await f.consent(page, [member, first])).status, 400);
});

test("profile history, location, notes and each visibility check require separate matching choices", async t => {
  const choices = readChoices(profileReads);
  assert.equal(choices.length, 12);
  assert.ok(!profileReads.some(programSupported));
  for (const language of ["en", "es", "ja"]) {
    const html = select(choices, { language });
    assert.doesNotMatch(html, /data-preset=|<input\b[^>]*\schecked(?=[\s=/>])/i);
    for (const row of choices) {
      assert.ok(row.readChoice.separate);
      const { description } = describeChoice(row, language);
      assert.ok(html.includes(description), row.id);
      if (row.id.endsWith(".addresses")) assert.match(description, /home|domicilio|自宅/);
      if (row.id.endsWith(".anniversaries")) assert.match(description, /birthdays|cumpleaños|誕生日/);
      if (row.id.endsWith(".notes")) assert.match(description, /untrusted|confianza|信頼/);
      if (row.id.endsWith(".visibility")) {
        assert.match(description, /viewers|personas|閲覧した人/);
        assert.deepEqual(row.requiresAny, [[row.id.slice(0, -".visibility".length)]]);
      }
    }
  }
  const f = configure(t, choices);
  const ids = ["people.profile.account", "people.profile.addresses.visibility"];
  assert.match(await (await f.review(ids)).text(), /role="alert"/);
  const grant = await f.connect([ids[0]]);
  assert.deepEqual((await (await f.call(grant.access_token)).json()).rights, [ids[0]]);
});

test("personal labels and visibility require independent, exactly matched references", async t => {
  const additions = [...profileSelectors, ...profileVisibility, ...contactDetails];
  assert.equal(additions.length, 29);
  assert.ok(!additions.some(programSupported));
  const rows = pick(...additions.map(c => c.right.id));
  const selected = ["people.profile.names", "people.profile.phones", "people.profile.emails"];
  for (const row of rows) {
    assert.ok(row.readChoice.separate, row.id);
    assert.equal(new Set(["en", "es", "ja"].map(lang => describeChoice(row, lang).description)).size, 3);
    if (!row.id.endsWith(".visibility")) continue;
    const base = row.id.slice(0, -".visibility".length);
    assert.deepEqual(row.requiresAny, [[base + ".select"]]);
    const original = extraReads.find(c => c.right.id === base);
    assert.ok(original && !original.references?.produces);
    assert.doesNotMatch(select(pick(base, row.id)), /value="[^"]+\.visibility"/);
  }
  const f = configure(t, [...pick(...selected), ...rows.filter(row => row.id.startsWith("people.profile."))]);
  const wrong = await f.review([...selected, "people.profile.names.select", "people.profile.phones.visibility"]);
  assert.match(await wrong.text(), /role="alert"/);
  const grant = await f.connect(selected);
  assert.deepEqual((await (await f.call(grant.access_token)).json()).rights.sort(), selected.toSorted());
});

test("direct membership cannot enable rosters or change history, and protected folder checks stay mandatory", async t => {
  const additions = [...groupDirectoryReads, ...mailDeltaReads];
  assert.equal(additions.length, 6);
  assert.ok(!additions.some(programSupported));
  const rows = pick(...additions.map(c => c.right.id));
  for (const row of rows) {
    assert.ok(row.readChoice.separate);
    for (const lang of ["en", "es", "ja"]) {
      const { description } = describeChoice(row, lang);
      if (row.id.endsWith(".delta")) {
        assert.match(description, /ten minutes|10 minutos|10 分/);
        if (row.id !== "mail.folders.delta") assert.match(description, /untrusted|confianza|信頼/);
      } else assert.deepEqual(row.requiresAny, [[groupMembership.right.id]]);
    }
  }
  const member = groupMembership.right.id;
  const f = configure(t, registered);
  for (const ids of [["mail.groups.owners"], [member, "mail.messages.delta"]]) {
    assert.match(await (await f.review(ids)).text(), /role="alert"/);
  }
  const grant = await f.connect([member]);
  assert.deepEqual((await (await f.call(grant.access_token)).json()).rights, [member]);
});

test("issuing protected tab references requires fresh consent even when the underlying scope stays the same", async t => {
  const limits = new Map([
    ["teams.chatTabs", "NA2cu8NDUfHvyw7flbAd-el8vnG3WSZBSUpDxOlnnM4"],
    ["teams.channelTabs", "YrxTVdHTfIqqnhb1rNozkpcFytp035rMIc-CeQ6I_YQ"],
  ]);
  const parents = ["teams.joined", "teams.channels", "teams.chats"];
  const ids = [...parents, ...limits.keys()];
  const current = pick(...ids, "teams.primaryChannel");
  const prior = current.map(r => limits.has(r.id) ? { ...r, revision: "1", limits: limits.get(r.id) } : r);
  const f = configure(t, prior);
  const original = await f.connect(ids);
  const inspect = async grant => (await (await f.call(grant.access_token)).json()).rights.sort();
  assert.deepEqual(await inspect(original), ids.toSorted());
  f.options.rights = current;
  f.restart();
  assert.deepEqual(await inspect(original), parents.toSorted());
  const fresh = await f.connect(ids);
  assert.deepEqual(await inspect(fresh), ids.toSorted());
  f.options.rights = prior;
  f.restart();
  assert.deepEqual(await inspect(original), parents.toSorted());
  assert.deepEqual(await inspect(fresh), parents.toSorted());
});

const byName = "files.drive.root.byName.get";
const rootLookup = ["files.drives.list", "files.drive.root.get", byName];
const rootList = "files.drive.root.children.list";
const fileCatalog = [...release.rights, ...release.programRights].filter(row => row.id.startsWith("files."));

test("exact name lookup needs no directory listing, while file programs still do", async t => {
  const named = [...rootLookup, "files.drive.item.get", "files.document.docx", "files.docx.replaceInRoot"];
  const direct = fileCatalog.filter(r => named.includes(r.id));
  assert.ok(release.canRead({ rights: direct }, byName));
  assert.ok(release.canPropose({ rights: direct }, "files.docx.replaceInRoot"));
  assert.ok(!release.canRead({ rights: direct }, rootList));
  assert.ok(!release.canRead({ rights: direct }, "files.textRange"));
  assert.ok(!release.canPropose({ rights: direct }, "files.docx.createInRoot"));
  const [entry] = pick(byName);
  assert.deepEqual(entry.requiresAny, [[rootLookup[0]], [rootLookup[1]]]);
  assert.equal(entry.readChoice.separate, true);
  const programs = fileCatalog.filter(r => ["files.document.programs", "files.drive.programs"].includes(r.id));
  assert.equal(programs.length, 2);
  const f = configure(t, fileCatalog);
  for (const program of programs) {
    assert.deepEqual(program.requiresRights, [rootList]);
    const incomplete = await f.review([...named, program.id]);
    assert.ok((await incomplete.text()).includes('role="alert"'));
    assert.equal(release.allowedPrograms({ rights: [...direct, program] }).size, 0);
    assert.ok(!select(fileCatalog.filter(r => r.id !== rootList)).includes(`value="${program.id}"`));
  }
  for (const [language, warning] of [["en", /Exact-name lookups/], ["es", /por nombre exacto/], ["ja", /完全一致検索/]]) {
    const html = select(fileCatalog, { language, selected: rootLookup.slice(0, 2) });
    const impact = describeChoice(entry, language).description;
    assert.match(impact, /TXT.*DOCX.*PPTX.*XLSX.*JavaScript/);
    assert.ok(html.includes(impact) && !html.includes(`value="${byName}" checked`));
    for (const program of programs) {
      const description = describeChoice(program, language).description;
      assert.match(description, warning);
      assert.ok(html.includes(description));
    }
  }
  const grant = await f.connect(named);
  assert.deepEqual((await (await f.call(grant.access_token)).json()).rights.sort(), named.toSorted());
});

test("changing file reference producers retires old consumer and topic grants across upgrade and rollback", async t => {
  const old = new Map([
    ["files.drive.item.get", ["1", "J2NykW9b1Og5KaCkeuRTF3LfAyFEvsAX61Dk71saJuY"]],
    ["files.textRange", ["1", "wDoIRkVwsCLb6bvkPOCgAbZsUpwaG3VG_YsTVgNpf7Y"]],
    ["files.document.docx", ["1", "sCV6HjPzJWeY7O-pTKV7XLzgIKE0rmkRPZat_ma5kMs"]],
    ["files.document.pptx", ["1", "47TmS8dW2IFA1mtVmH4OgZElvAobPfiv5MIW1JC3zvU"]],
    ["files.document.xlsx", ["1", "A85ZYaQXRszRygo-35zsSqCTtVsOQafV0MGW6avTZdE"]],
    ["files.text.replaceInRoot", ["5", "4Nxt93kvDutHylPj1W02EMK9qtuoDxBpOQfOOEc6azo"]],
    ["files.docx.replaceInRoot", ["5", "pqPCA2f4UwmeZefZ9Bxv-DQ2SkCQN6ZIQFLpFyC8L-4"]],
    ["files.pptx.replaceInRoot", ["5", "YkCYMe3jvDzD8Bxu2YdVjGvY4mA6Ek4mURgPRzDCAnI"]],
    ["files.drive.programs", ["oJ0Cd1mU0F-UEIj824bnqHetNq1mJIN-UgWRrTEt-3U"]],
    ["files.document.programs", ["-PverYgD1XbyUG9aaibqOzeRFd2JTXCnNvWXW5G5GwI"]],
  ]);
  const retained = [rootLookup[0], rootLookup[1], rootList, "files.drives.programs"];
  const ids = [...retained, ...old.keys()];
  const prior = fileCatalog.filter(r => r.id !== byName).map(right => {
    const pair = old.get(right.id);
    if (!pair) return right;
    return { ...right, revision: pair[0], limits: pair[1], requiresRights: right.mode ? undefined : right.requiresRights,
      requiresAny: right.requiresAny.map(group => group.filter(id => id !== byName)) };
  });
  const f = configure(t, prior);
  const inspect = async grant => (await (await f.call(grant.access_token)).json()).rights.sort();
  const original = await f.connect(ids);
  assert.deepEqual(await inspect(original), ids.toSorted());
  f.options.rights = fileCatalog;
  f.tenant.rights = fileCatalog.map(right => right.id);
  f.restart();
  assert.deepEqual(await inspect(original), retained.toSorted());
  const fresh = await f.connect([...ids, byName]);
  assert.deepEqual(await inspect(fresh), [...ids, byName].sort());
  f.options.rights = prior;
  f.tenant.rights = prior.map(right => right.id);
  f.restart();
  assert.deepEqual(await inspect(original), retained.toSorted());
  assert.deepEqual(await inspect(fresh), retained.toSorted());
});

const sheets = "excel.worksheets.list";
const addSheet = "excel.worksheets.add";
const postComment = "excel.comments.create";
const bookActions = [sheets, addSheet, postComment];

test("an exact workbook lookup allows only the three selected Excel consumers", async t => {
  const catalog = release.rights.filter(r => r.id.startsWith("excel.") || rootLookup.includes(r.id));
  const requiringName = catalog.filter(r => r.requiresAny?.some(group => group.includes(byName)));
  assert.deepEqual(requiringName.map(r => r.id).sort(), bookActions.toSorted());
  const selected = (...ids) => ({ rights: catalog.filter(r => ids.includes(r.id)) });
  const grant = selected(...rootLookup, ...bookActions);
  assert.equal(release.canRead(grant, sheets), true);
  assert.equal(release.canPropose(grant, postComment), true);
  assert.equal(release.canPropose(selected(...rootLookup, addSheet), addSheet), true);
  assert.equal(release.canPropose(selected(...rootLookup, postComment), postComment), false);
  assert.equal(release.canPropose(selected(...rootLookup, sheets)), false);
  for (const required of rootLookup) {
    const missing = { rights: grant.rights.filter(r => r.id !== required) };
    assert.equal(release.canRead(missing, sheets), false);
    assert.equal(release.canPropose(missing), false);
  }
  const all = { rights: [...catalog, ...release.programRights] };
  for (const { id } of catalog.filter(r => r.id.startsWith("excel.") && r.effect === "read"))
    assert.equal(release.canRead(all, id), id === sheets, id);
  for (const id of [byName, ...bookActions]) assert.ok(!release.allowedPrograms(all).has(id));
  const f = configure(t, catalog);
  const consent = await f.review([...rootLookup, postComment]);
  assert.ok((await consent.text()).includes('role="alert"'));
  for (const id of [sheets, addSheet]) {
    const ids = [...rootLookup, id];
    const grant = await f.connect(ids);
    assert.deepEqual((await (await f.call(grant.access_token)).json()).rights.sort(), ids.toSorted());
  }
});

test("upgrades and rollbacks retire only the three changed Excel authorities", async t => {
  const old = new Map([
    [sheets, "2yU38Iyz44JRZ6FYHRs0XUemjMrtu70xn4AA2iuawUw"],
    [postComment, "lpOC5EaNY0kcaosLfCwUTlCGQMSt-JAdqTF8JoamIEI"],
    [addSheet, "chIpF7UziK4QqcAiW8QC6A4GbxtLAq9c6U4to-Gx1bA"],
  ]);
  const kept = [...rootLookup, rootList, "excel.tables.list"];
  const ids = [...kept, ...bookActions];
  const current = release.rights.filter(r => ids.includes(r.id));
  const previous = current.map(right => {
    const limits = old.get(right.id);
    if (!limits) return right;
    return { ...right, revision: "1", limits,
      requiresAny: right.requiresAny.map(group => group.filter(source => source !== byName)) };
  });
  const f = configure(t, previous);
  const inspect = async grant => (await (await f.call(grant.access_token)).json()).rights.sort();
  const original = await f.connect(ids);
  assert.deepEqual(await inspect(original), ids.toSorted());
  f.options.rights = current;
  f.restart();
  assert.deepEqual(await inspect(original), kept.toSorted());
  const renewed = await f.connect(ids);
  assert.deepEqual(await inspect(renewed), ids.toSorted());
  f.options.rights = previous;
  f.restart();
  assert.deepEqual(await inspect(renewed), kept.toSorted());
  assert.deepEqual(await inspect(original), kept.toSorted());
  f.options.rights = current;
  f.restart();
  assert.deepEqual(await inspect(renewed), kept.toSorted());
});

test("drive workbook metadata and ranges need a file listing and matching sheet or table references", async t => {
  const requires = ["files.drives.list", rootList];
  const names = ["worksheets", "tables", "worksheet", "table", "range"].map(key => "excel.drive." + key);
  const ids = [...requires, ...names];
  const catalog = pick(...ids);
  const grants = (...ids) => ({ rights: pick(...ids) });
  const sheets = names[0], tables = names[1];
  for (const id of names) {
    const [right] = pick(id);
    assert.deepEqual(right.scopes, ["Files.ReadWrite"]);
    assert.equal(right.readChoice.separate, true);
    assert.equal(right.readChoice.content, id === "excel.drive.range");
    assert.ok(release.canRead(grants(...ids), id));
    assert.ok(!release.canRead(grants(...rootLookup, ...names), id));
    assert.ok(!release.allowedPrograms({ rights: [...catalog, ...release.programRights] }).has(id));
    for (const locale of ["en", "es", "ja"]) {
      const { label, description } = describeChoice(right, locale);
      assert.match(label, /file list|lista de archivos|ファイル一覧/);
      assert.match(description, /Files\.ReadWrite/);
      if (locale === "es") assert.match(description, /Files\.ReadWrite, que permite modificar archivos/);
      if (locale === "ja") assert.match(description, /ファイルを変更できる Files\.ReadWrite/);
      if (right.readChoice.content) assert.match(description, /formulas|fórmulas|数式/);
    }
  }
  for (const [op, parent, alternative] of [
    [names[2], sheets, "excel.worksheets.list"], [names[3], tables, "excel.tables.list"],
    [names[4], sheets, "excel.worksheets.list"],
  ]) {
    assert.ok(release.canRead(grants(...requires, parent, op), op));
    assert.ok(!release.canRead(grants(...requires, alternative, op), op));
  }
  const f = configure(t, catalog);
  const selected = [...requires, sheets, names[4]];
  const account = await f.connect(selected);
  assert.deepEqual((await (await f.call(account.access_token)).json()).rights.sort(), selected.toSorted());
});

test("time-only calendar change feeds refuse a subject even under a separate permission", () => {
  const projection = id => {
    const contract = extraReads.find(r => r.right.id === id);
    assert.ok(contract, id);
    return JSON.parse(contract.transport.projection);
  };
  for (const family of ["calendar.delta", "calendar.selfDelta"]) {
    // The windowed feeds intentionally include a nullable subject. Reusing
    // that field in a time-only feed would contradict its consent notice.
    const { subject } = projection(family + ".view");
    assert.deepEqual(subject, { nullable: "string" });
    for (const name of ["view", "namedView"]) {
      const id = family + "." + name;
      const fields = JSON.stringify(projection(id));
      assert.equal(contentProjection(id, fields, true), true);
      assert.throws(() => contentProjection(id, fields), /Separate content/);
    }
    for (const name of ["mailboxEvents", "defaultEvents", "namedEvents", "groupedEvents"]) {
      const id = family + "." + name;
      const fields = projection(id);
      assert.ok(!Object.hasOwn(fields, "subject"), id);
      assert.equal(contentProjection(id, JSON.stringify(fields), true), false);
      for (const drift of [subject, { optional: subject }]) {
        const expanded = JSON.stringify({ ...fields, subject: drift });
        assert.throws(() => contentProjection(id, expanded, true), /Unreviewed content field/, id);
      }
    }
  }
  assert.throws(() => contentProjection("calendar.future.events", '{"subject":"string"}', true), /Unreviewed/);
});

test("Teams participant consent distinguishes an issued reference from current chat membership", () => {
  const rights = release.rights.filter(r => r.id.startsWith("teams."));
  const participants = ["teams.chatMember", "teams.memberPresence", "teams.participantStatus", "teams.participantTeams"];
  for (const [language, tenant, timing, duration] of [
    ["en", /your Microsoft 365 tenant/, /without rechecking chat membership/, /up to 10 minutes/],
    ["es", /tu inquilino de Microsoft 365/, /sin volver a comprobar la pertenencia al chat/, /máximo de 10 minutos/],
    ["ja", /同じ Microsoft 365 テナント/, /チャットへの参加を再確認せず/, /最長 10 分間/],
  ]) {
    const html = select(rights, { language, selected: [] });
    for (const id of participants) {
      const right = rights.find(r => r.id === id);
      assert.ok(right);
      const { description } = describeChoice(right, language);
      assert.ok(html.includes(description), id);
      assert.match(description, tenant);
      assert.match(description, timing);
      assert.match(description, duration);
      if (id === "teams.participantTeams" || id === "teams.participantStatus") {
        const qualifier = { en: /verified chat participant/, es: /participante verificado del chat/, ja: /確認済みのチャット参加者/ };
        assert.match(description.split(/[.。]/)[0], qualifier[language]);
      }
      if (id === "teams.participantTeams") assert.match(description, /haven’t joined|no formas parte|参加していない/);
      if (right.scopes.includes("Presence.Read.All")) assert.match(description, /organization|organización|組織全体/);
      if (id !== "teams.chatMember") assert.deepEqual(right.requiresAny, [["teams.chatMember"]]);
    }
    assert.doesNotMatch(describeChoice(rights.find(r => r.id === "teams.chatMembers"), language).description, timing);
  }
});
