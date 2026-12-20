import assert from "node:assert/strict";
import test from "node:test";
import { fixture } from "@m365mcp/broker/test/flow.mjs";
import { programRight, programSupported } from "../src/program-policy.ts";
import { searchOperation } from "@m365mcp/graph/src/search.ts";
import { describeChoice, groupChoice, renderChoices } from "../src/consent.ts";
import { contentProjection } from "../src/content-policy.ts";
import { locales, release } from "../src/release-selection.ts";

// Independent selector table. Each outer entry is required, alternatives
// within a single selector may be supplied by different approved producers.
const rows = new Map();
function add(id, scope, ...parents) {
  assert.ok(!rows.has(id));
  rows.set(id, { scope, parents: parents.map(parent => [parent].flat()) });
}
add("mail.shared.preview", "Mail.Read.Shared", "mail.shared.lookup", "mail.shared.inbox", "mail.shared.messages");
add("mail.attachments.folderDetail", "Mail.Read", "mail.folders.get", "mail.folders.messages", "mail.attachments.inFolder");
const site = "sharepoint.sites.get", list = "sharepoint.lists.list";
const sp = (id, ...parents) => add("sharepoint." + id, "Sites.Read.All", site, ...parents);
sp("sites.operations");
sp("sites.operation", "sharepoint.sites.operations");
sp("lists.operations", list);
sp("lists.operation", list, "sharepoint.lists.operations");
sp("columns.siteFormat", "sharepoint.columns.site");
sp("columns.listFormat", list, "sharepoint.columns.list");
sp("items.titles", list);
sp("versions.title", list, "sharepoint.items.list", "sharepoint.versions.list");
for (const part of ["vertical", "column"]) {
  const parents = ["sharepoint.pages.articles"];
  if (part === "column") parents.push("sharepoint.pages.sections", "sharepoint.pages.columns");
  sp("pages." + part + "PartsAt", ...parents);
  sp("pages." + part + "PartAtIndex", ...parents, "sharepoint.pages." + part + "Parts");
  sp("pages." + part + "PositionAtIndex", ...parents, "sharepoint.pages." + part + "PartAtIndex");
}
const channels = ["teams.channels", "teams.primaryChannel"];
add("teams.accessMembers", "ChannelMember.Read.All", "teams.joined", channels);
add("teams.accessMember", "ChannelMember.Read.All", "teams.joined", channels, "teams.accessMembers");
for (const [root, drive, folder, notes] of [
  ["mail.groups.memberships", "files.shared.library", "files.shared", "onenote.groups"],
  [site, "files.sharepoint.default", "files.sharepoint", "onenote.sites"],
]) {
  const base = folder + ".default.";
  const items = [folder + ".browse", folder + ".children"];
  for (const suffix of ["get", "children", "versions"]) add(base + suffix, "Files.Read", root, drive, items);
  add(base + "version", "Files.Read", root, drive, items, base + "versions");
  add(base + "delta", "Files.Read", root, drive);
  for (const suffix of [".text", ".resource"]) add(notes + suffix, "Notes.Read.All", root, notes + ".pages");
}
for (const order of ["bucketOrder", "progressOrder", "assignmentOrder"]) {
  add("tasks.planner." + order, "Tasks.Read", ["tasks.planner.assigned", "tasks.planner.myDay", "tasks.planner.planTasks", "tasks.planner.bucketTasks"]);
}
const post = new Map([
  ["calendar.availability.suggestions", "/me/findMeetingTimes"],
  ["calendar.availability.selfSuggestions", "/users/{user-id}/findMeetingTimes"],
  ["calendar.availability.selfSchedule", "/users/{user-id}/calendar/getSchedule"],
]);
for (const id of post.keys()) add(id, id.endsWith("Schedule") ? "Calendars.ReadBasic" : "Calendars.Read.Shared");
for (const name of ["mailbox.reminders", "self.reminders", "mailbox.view", "self.permissions"]) {
  add("calendar." + name, "Calendars.ReadBasic");
}
add("calendar.self.permission", "Calendars.ReadBasic", "calendar.self.permissions");
add("calendar.self.eventPermissions", "Calendars.ReadBasic", "calendar.self.mailbox.events");
add("calendar.self.eventPermission", "Calendars.ReadBasic", "calendar.self.mailbox.events", "calendar.self.eventPermissions");
add("people.profile.summary", "User.Read");
add("people.colleague.summary", "User.Read.All", "people.directory.member");
for (const name of ["skills", "projects", "interests", "languages", "positions", "education", "certifications",
  "awards", "patents", "publications", "names", "account", "emails", "phones", "addresses", "webAccounts", "websites"]) {
  const base = "people.colleague." + name;
  add(base + ".select", "User.Read.All", "people.directory.member");
  add(base + ".detail", "User.Read.All", "people.directory.member", base + ".select");
}
add("people.contacts.childCompanies", "Contacts.Read", "people.contacts.folders", "people.personal.children");
add("people.contacts.childCategories", "Contacts.Read", "people.contacts.folders", "people.personal.children", "people.contacts.childCompanies");

const catalog = [...release.rights, programRight, ...release.programRights];
const byId = new Map(catalog.map(row => [row.id, row]));
const grant = rights => ({ rights, rev: "test", eligible: rights.map(r => ({ ...r, status: "on" })), recheck() {} });
const picker = (rights, language, pending = []) => renderChoices({}, rights, { selected: [], pending, language });
test("direct reads cannot become changes, search sources or JS calls, even with every right selected", async () => {
  const all = grant(catalog);
  const supported = release.allowedPrograms(all);
  const sources = searchOperation(all, release.reads).sources.map(r => r.op);
  assert.equal(rows.size, 83);
  for (const [id, { scope, parents }] of rows) {
    const contract = release.reads.find(r => r.right.id === id);
    const { right, transport } = contract;
    assert.deepEqual([right.effect, right.revision, right.scopes, transport.scope, transport.method],
      ["read", "1", [scope], scope, post.has(id) ? "POST" : "GET"], id);
    if (post.has(id)) assert.equal(transport.path, post.get(id));
    assert.deepEqual(right.requiresAny ?? [], parents, id);
    assert.ok(release.canRead(all, id) && !release.canPropose(all, id), id);
    assert.ok(!programSupported(contract) && !supported.has(id) && !sources.includes(id), id);
    const without = catalog.filter(r => r.id !== id);
    for (const patch of [{ revision: "old" }, { limits: "old" }, { scopes: ["User.ReadWrite.All"] }]) {
      assert.ok(!release.canRead(grant([...without, { ...right, ...patch }]), id), id);
    }
    for (const missing of [[id], ...parents]) {
      const reduced = grant(catalog.filter(r => !missing.includes(r.id)));
      assert.ok(!release.canRead(reduced, id), id);
      await assert.rejects(release.discovery.discover(reduced, { op: id }, {}), { code: "unavailable" });
    }
    if (parents.length) assert.ok(!picker([byId.get(id)], "en").includes('value="' + id + '"'), id);
    const expanded = { ...JSON.parse(transport.projection), unreviewedText: { nullable: "string" } };
    assert.throws(() => contentProjection(id, JSON.stringify(expanded), true), /Unreviewed/, id);
  }
});

for (const locale of locales) test("each selector and detail is opt-in with localized impact in " + locale, () => {
  const html = picker(catalog, locale);
  const inputs = html.match(/<input [^>]*name="right"[^>]*>/g);
  const labels = new Set();
  for (const [id, { scope }] of rows) {
    const right = byId.get(id);
    const { label, description } = describeChoice(right, locale);
    assert.ok(!labels.has(label), label);
    labels.add(label);
    assert.ok(groupChoice(right, locale).separate && right.readChoice.section, id);
    const input = inputs.find(row => row.includes('value="' + id + '"'));
    assert.match(input, /data-access="individual"/);
    assert.doesNotMatch(input, /\schecked\b/);
    assert.ok(html.includes(label) && html.includes(description) && html.includes(scope), id);
    if (locale !== "en") assert.notEqual(description, describeChoice(right, "en").description, id);
    if (id.startsWith("people.colleague.")) assert.match(label, /colleague|colega|同僚/i);
    if (id.startsWith("sharepoint.")) assert.match(label, /SharePoint/);
    if (id.startsWith("onenote.")) assert.match(description, /4,096|4096/);
    if (id.endsWith(".resource")) assert.match(description, /JPEG.*(?:metadata|metadatos|メタデータ)/);
    if (id === "mail.shared.preview") assert.match(description, /255/);
    if (id.endsWith(".delta")) assert.match(description, /cursor|カーソル/);
    if (/\.resource$|\.text$|\.preview$|\.reminders$|\.titles?$|\.summary$|\.view$|\.eventPermissions?$|\.permissions?$/.test(id)) {
      assert.ok(right.readChoice.content, id);
      assert.match(description, /untrusted|confianza|信頼できない/);
    }
  }
});

for (const locale of locales) test("operation details match permission and placement disclosures in " + locale, async () => {
  const all = grant(catalog);
  async function disclosed(id) {
    const right = byId.get(id);
    const text = describeChoice(right, locale).description;
    const detail = await release.discovery.discover(all, { op: id, locale }, {});
    assert.ok(detail.includes(text), id);
    return { text, detail, description: right.description };
  }
  for (const name of ["permissions", "permission", "eventPermissions", "eventPermission"]) {
    const { text, detail, description } = await disclosed("calendar.self." + name);
    assert.match(text, /Microsoft.*(?:owner|propietario|所有者)/);
    assert.match(text, /organization|organización|組織/);
    assert.match(description, /display name.*organization status.*calendar owner/i);
    assert.match(detail, /emailAddress:.*name:.*isInsideOrganization:boolean/);
    if (!name.endsWith("s")) {
      assert.match(text, /removed|quitar|解除/);
      assert.match(description, /removed/);
      assert.match(detail, /isRemovable:boolean.*allowedRoles:/);
    } else assert.doesNotMatch(detail, /isRemovable|allowedRoles/);
  }
  for (const name of ["schedule", "selfSchedule", "suggestions", "selfSuggestions"]) {
    const { text, description } = await disclosed("calendar.availability." + name);
    assert.match(text, /1[～–]5|1 a 5/);
    assert.match(text, /Exchange/);
    assert.match(text, /outside your organization|externas|組織外/);
    assert.match(description, /Exchange.*external/);
  }
  for (const area of ["column", "vertical"]) {
    for (const action of ["PartsAt", "PartAtIndex"]) {
      const { detail, text, description } = await disclosed("sharepoint.pages." + area + action);
      assert.match(text, /title.*version|título.*versi[oó]n|タイトル.*バージョン/);
      assert.match(description, /title.*dataVersion/);
      assert.match(detail, /title.*dataVersion/);
    }
    const { detail, description } = await disclosed("sharepoint.pages." + area + "PositionAtIndex");
    assert.doesNotMatch(detail + description, /dataVersion/);
  }
});

test("mixed prior consent never inherits a new selector and parent withdrawal survives restoration", async t => {
  const f = fixture(t);
  t.after(() => f.db.db.close());
  const prior = catalog.filter(r => !rows.has(r.id));
  const exposed = catalog.map(r => r.id);
  const unchanged = ["mail.shared.lookup", "mail.shared.inbox", "mail.shared.messages", "people.directory.member",
    "teams.joined", "teams.channels", "mail.read"];
  const additions = ["mail.shared.preview", "people.colleague.phones.select", "people.colleague.phones.detail",
    "teams.accessMembers", "teams.accessMember", "calendar.availability.suggestions"];
  const selected = [...unchanged, ...additions];
  const beforeScopes = [...new Set(prior.flatMap(r => r.scopes).concat("User.Read"))].sort();
  assert.deepEqual(beforeScopes, release.delegatedScopes.toSorted());
  Object.assign(f.options, { rights: prior, describeChoice, renderChoices, groupChoice });
  Object.assign(f.tenant, { rights: exposed, reviewed: beforeScopes, approved: beforeScopes });
  f.restart();
  const oldGrant = await f.connect(unchanged);
  const inspect = async tokens => (await (await f.call(tokens.access_token)).json());
  f.options.rights = catalog;
  f.restart();
  const upgraded = await inspect(oldGrant);
  assert.deepEqual(upgraded.rights.sort(), unchanged.toSorted());
  for (const id of additions) assert.equal(upgraded.eligible[id], "off");
  const incomplete = await f.review(selected.filter(id => id !== "people.colleague.phones.select"));
  assert.match(await incomplete.text(), /data-stage="choices"/);
  const mixed = await f.connect(selected);
  assert.deepEqual((await inspect(mixed)).rights.sort(), selected.toSorted());
  const withdrawn = ["mail.shared.messages", "people.directory.member", "teams.channels"];
  f.tenant.rights = exposed.filter(id => !withdrawn.includes(id));
  f.restart();
  const remaining = unchanged.filter(id => !withdrawn.includes(id)).concat("calendar.availability.suggestions").sort();
  assert.deepEqual((await inspect(mixed)).rights.sort(), remaining);
  f.tenant.rights = exposed;
  f.restart();
  assert.deepEqual((await inspect(mixed)).rights.sort(), remaining);
  const all = await f.connect(exposed);
  assert.deepEqual((await inspect(all)).rights.sort(), exposed.toSorted());
  f.options.rights = prior;
  f.restart();
  const priorIds = prior.map(r => r.id).sort();
  assert.deepEqual((await inspect(all)).rights.sort(), priorIds);
  f.options.rights = catalog;
  f.restart();
  assert.deepEqual((await inspect(all)).rights.sort(), priorIds);
});

test("an administrator-pending producer withholds its consumers even when their own scopes are approved", async t => {
  const f = fixture(t);
  t.after(() => f.db.db.close());
  const actions = ["mail.shared.lookup", "mail.shared.inbox", "mail.shared.messages", "mail.shared.preview"];
  Object.assign(f.options, { rights: release.rights, renderChoices, describeChoice, groupChoice });
  Object.assign(f.tenant, { rights: ["mail.read", ...actions], reviewed: release.delegatedScopes,
    approved: release.delegatedScopes.filter(scope => scope !== "User.Read.All") });
  f.restart();
  const tokens = await f.connect(["mail.read"]);
  const { eligible } = await (await f.call(tokens.access_token)).json();
  for (const action of actions) assert.equal(eligible[action], "admin-pending");
  const page = await f.choices();
  const html = await page.clone().text();
  assert.ok(html.includes(describeChoice(byId.get("mail.shared.preview"), "en").label));
  assert.doesNotMatch(html, /name="right" value="mail\.shared\./);
  assert.equal((await f.consent(page, actions)).status, 400);
});
