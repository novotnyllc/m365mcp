import assert from "node:assert/strict";
import test from "node:test";
import { reachable } from "@m365mcp/broker/src/grants.ts";
import { fixture } from "@m365mcp/broker/test/flow.mjs";
import { searchOperation } from "@m365mcp/graph/src/search.ts";
import { describeChoice, groupChoice, renderChoices } from "../src/consent.ts";
import { programRight, programSupported } from "../src/program-policy.ts";
import { locales, release } from "../src/release-selection.ts";

// Independent inventory. A source variant must not silently inherit another
// operation's grant, join a preset, or become available to JS or search.
const rows = new Map();
function add(prefix, scope, names) {
  for (const name of names.split(" ")) {
    const id = prefix + "." + name;
    assert.ok(!rows.has(id), id);
    rows.set(id, scope);
  }
}
add("files.owner", "Files.Read", "users.list drives.metadata drives.root drives.version drives.delta");
for (const root of ["me", "users"]) add("files.owner." + root, "Files.Read", "item children versions version textRange delta");
add("people.profile", "User.Read", "sizedPhoto");
add("people.colleague", "ProfilePhoto.Read.All", "sizedPhoto image");
add("people.groups", "ProfilePhoto.Read.All", "photo image sizedPhoto sizes joinedSizes");
add("people.contacts", "Contacts.Read", "folderNames folderName categories folderChanges changes");
add("people.personal", "Contacts.Read", "folders folder contacts contact photo image inFolder roles folderContact folderPhoto folderImage");
add("people.personal", "Contacts.Read", "children childContacts childContact lists list folderChanges changes");
add("people.personal", "People.Read", "suggestions");
add("teams", "TeamMember.Read.All", "members.select member");
add("teams", "Team.ReadBasic.All", "participantTeams");
add("teams", "Chat.ReadBasic", "userChat userChatMembers userChatMember");
add("teams", "Chat.Read", "userMessages userMessage userHosted userHostedItem");
add("teams", "Presence.Read.All", "participantStatus");
add("teams", "TeamworkTag.Read", "channelTags channelTag channelTagMembers channelTagMember");
add("tasks.planner", "Tasks.Read", "rosterPlans rosterDelta byOwner bucketsByPlan tasksByPlan unifiedByGroup unifiedByPlan planTaskDelta");
add("tasks.planner.self", "Tasks.Read", "plans assigned myDay favorites recent activity rosterPlans");
add("tasks.todo.self", "Tasks.Read", "lists list tasks taskDelta task checklist step references reference attachments attachment attachmentText");
add("tasks.todo", "Tasks.ReadWrite", "listDelta self.listDelta");
for (const origin of ["delta", "selfDelta"]) {
  add("calendar." + origin, "Calendars.ReadBasic", "calendars mailboxEvents defaultEvents namedEvents groupedEvents view namedView");
}
add("calendar.self", "Calendars.ReadBasic", "groups group groupCalendars groupCalendar calendars calendar primary view");
for (const origin of ["mailbox", "self.mailbox", "self.default", "self.named", "self.grouped"]) {
  add("calendar." + origin, "Calendars.ReadBasic", "events event instances");
  if (!origin.endsWith("mailbox")) add("calendar." + origin, "Calendars.ReadBasic", "view");
  add("calendar." + origin, "Calendars.Read", "attachments");
}

const catalog = [...release.rights, programRight, ...release.programRights];
const byId = new Map(catalog.map(right => [right.id, right]));
const grant = rights => ({ rev: "test", rights, eligible: rights.map(r => ({ ...r, status: "on" })), recheck() {} });
const picker = (rights, language) => renderChoices({}, rights, { language, selected: [], pending: [] });

test("scoped additions preserve exact authorized selectors and never imply write, search or program access", async () => {
  assert.equal(rows.size, 138);
  const revised = new Set([
    "calendar.self.groupCalendar", "calendar.self.calendar",
    "calendar.mailbox.attachments", "calendar.self.mailbox.attachments",
    "calendar.self.default.attachments", "calendar.self.named.attachments", "calendar.self.grouped.attachments",
  ]);
  for (const id of revised) assert.ok(rows.has(id), id);
  const all = grant(catalog);
  const allowed = release.allowedPrograms(all);
  const sources = searchOperation(all, release.reads).sources.map(s => s.op);
  for (const [id, scope] of rows) {
    const contract = release.reads.find(c => c.right.id === id);
    assert.ok(contract, id);
    const { right, transport } = contract;
    assert.deepEqual([right.revision, right.scopes, right.effect, transport.method, transport.scope],
      [revised.has(id) ? "2" : "1", [scope], "read", "GET", scope], id);
    assert.ok(release.canRead(all, id), id);
    assert.ok(!release.canPropose(all, id) && !allowed.has(id) && !programSupported(contract) && !sources.includes(id), id);
    const others = catalog.filter(r => r.id !== id);
    if (revised.has(id)) assert.equal(release.canRead(grant([...others, { ...right, revision: "1" }]), id), false, id);
    for (const change of [{ revision: "other" }, { limits: "other" }, { scopes: [] }]) {
      assert.equal(release.canRead(grant([...others, { ...right, ...change }]), id), false, id);
    }
    for (const group of [[id], ...right.requiresAny ?? []]) {
      const reduced = catalog.filter(r => !group.includes(r.id));
      const partial = grant(reduced);
      assert.equal(release.canRead(partial, id), false, id);
      await assert.rejects(release.discovery.discover(partial, { op: id }, {}), { code: "unavailable" });
      if (group[0] !== id) assert.ok(!picker([byId.get(id)], "en").includes('value="' + id + '"'), id);
    }
  }
  for (const id of ["files.textDownload", "files.owner.me.textDownload", "files.owner.users.textDownload"]) {
    assert.ok(!byId.has(id) && !release.canRead(all, id), id);
  }
});

for (const locale of locales) test("scope, impact and separate opt-in for each direct read in " + locale, () => {
  const html = picker(catalog, locale);
  const inputs = html.match(/<input [^>]*name="right"[^>]*>/g);
  const labels = new Set();
  for (const [id, scope] of rows) {
    const right = byId.get(id);
    const choice = right.readChoice;
    const { label, description } = describeChoice(right, locale);
    assert.ok(!labels.has(label), label);
    labels.add(label);
    assert.ok(choice.section && choice.title[locale] && groupChoice(right, locale).separate, id);
    assert.ok(description && description !== label && html.includes(label) && html.includes(description), id);
    if (locale !== "en") assert.notEqual(description, describeChoice(right, "en").description, id);
    const input = inputs.find(row => row.includes('value="' + id + '"'));
    assert.match(input, /data-access="individual"/);
    assert.doesNotMatch(input, /\schecked\b/);
    const { transport, operation } = release.reads.find(r => r.right.id === id);
    const fields = JSON.parse(transport.projection);
    if (operation.result.includes("deltaCursor")) assert.match(description, /cursor|カーソル/);
    if (fields.marker) assert.match(description, /markers|marcas|マーカー/);
    if (fields.id || fields.rosterId) assert.match(description, /temporary references|referencias temporales|一時参照/);
    if (scope === "Tasks.ReadWrite") assert.match(description, /Tasks.ReadWrite/);
    if (scope === "ProfilePhoto.Read.All") assert.match(description, /organization|organización|組織全体/);
    if (fields.subject || fields.base64 || fields.text) {
      assert.ok(choice.content, id);
      assert.match(description, choice.photo ? /untrusted baseline JPEG|JPEG no confiables|安全性は保証されません/ : /untrusted|confianza|信頼できない/);
    }
  }
});

test("prior selections gain no scoped reads and rollback permanently removes newly selected rights", async t => {
  const f = fixture(t);
  t.after(() => f.db.db.close());
  const ids = rights => rights.map(r => r.id).sort();
  // A later detail read cannot have existed without its earlier selector.
  const earlier = catalog.filter(r => !rows.has(r.id));
  const previous = reachable(earlier, "eligible");
  assert.deepEqual(ids(earlier.filter(r => !previous.includes(r))), [
    "calendar.self.eventPermission", "calendar.self.eventPermissions", "people.contacts.childCategories", "people.contacts.childCompanies",
  ]);
  assert.deepEqual(new Set(previous.flatMap(r => r.scopes)), new Set(catalog.flatMap(r => r.scopes)));
  f.options.rights = previous;
  Object.assign(f.tenant, { rights: ids(catalog), reviewed: release.delegatedScopes, approved: release.delegatedScopes });
  f.restart();
  const original = await f.connect(ids(previous));
  f.options.rights = catalog;
  f.restart();
  const inspect = async account => (await (await f.call(account.access_token)).json()).rights.sort();
  assert.deepEqual(await inspect(original), ids(previous));
  const all = await f.connect(ids(catalog));
  assert.deepEqual(await inspect(all), ids(catalog));
  f.options.rights = previous;
  f.restart();
  assert.deepEqual(await inspect(all), ids(previous));
  f.options.rights = catalog;
  f.restart();
  assert.deepEqual(await inspect(all), ids(previous));
});
