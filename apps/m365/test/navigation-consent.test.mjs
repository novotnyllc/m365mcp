import assert from "node:assert/strict";
import test from "node:test";
import { reachable } from "@m365mcp/broker/src/grants.ts";
import { fixture } from "@m365mcp/broker/test/flow.mjs";
import { searchOperation } from "@m365mcp/graph/src/search.ts";
import { choiceAssets, describeChoice, groupChoice, renderChoices, review } from "../src/consent.ts";
import { programRight, programSupported } from "../src/program-policy.ts";
import { locales, release } from "../src/release-selection.ts";

// Independent of the candidate generator. State exactly what can be returned
// and the shortest authorized path for each operation, including checked parents.
const priorGlobalTerms = new Map([
  ["sharepoint.terms.groups", "6aSyt4ox9H-5KFr-BIIBv3VFlLzPam7pc_6gtq9eNEs"],
  ["sharepoint.terms.group", "_qAtiG2akLHzcWVcAo_rFUqXzAvh3PF8WF0nWqtttSM"],
  ["sharepoint.terms.set", "KkBclm4TxqoVznKuPcgrKkJOGvSCRQ7xYdzW3zAqXEk"],
]);
const rows = [];
function add(id, scope, fields, path = [], version = "v1.0") {
  rows.push({ id, scope, fields, path, version });
}
const nullable = value => ({ nullable: value });
const name = { displayName: "string" };
const book = { ...name, isShared: "boolean" };
const section = { ...name, parentNotebook: name, parentSectionGroup: nullable(name) };
const page = { title: nullable("string"), parentNotebook: name, parentSection: name };
const modified = { lastModifiedDateTime: "string" };
for (const [target, parents] of [
  ["groups", ["mail.groups.memberships"]],
  ["sites", ["sharepoint.sites.root", "sharepoint.sites.get"]],
]) {
  const prefix = "onenote." + target + ".";
  for (const [key, fields] of [["notebook", book], ["sectionGroup", section], ["section", section], ["page", page]]) {
    const list = prefix + key + "s";
    add(list, "Notes.Read.All", { id: "id", ...fields, ...modified }, parents);
    add(prefix + key, "Notes.Read.All", { id: "id", ...fields, createdDateTime: "string", ...modified }, [...parents, list]);
  }
  for (const [key, parent] of [["notebookGroups", "notebooks"], ["notebookSections", "notebooks"],
    ["childGroups", "sectionGroups"], ["groupSections", "sectionGroups"], ["sectionPages", "sections"]]) {
    add(prefix + key, "Notes.Read.All", { ...(key === "sectionPages" ? page : section), ...modified }, [...parents, prefix + parent]);
  }
}
for (const key of ["sections", "sectionGroups"]) add("onenote.me." + key, "Notes.Read.All", { ...section, ...modified });
add("onenote.me.pages", "Notes.Read.All", { ...page, ...modified });
add("onenote.me.recent", "Notes.Read.All", name);

const date = { optional: nullable("string") };
const term = { id: "guid", labels: [{ name: "string", languageTag: "string", isDefault: "boolean" }], lastModifiedDateTime: date };
const termDetail = { ...term, createdDateTime: date };
const relationship = { relationship: "string" };
const base = "sharepoint.terms.";
const group = { id: "guid", displayName: "string", scope: "string" };
const set = { id: "guid", localizedNames: [{ languageTag: "string", name: "string" }] };
const fromSet = ["groups", "sets", "set"];
const fromTerm = [...fromSet, "terms"];
for (const [key, fields, path] of [
  ["languages", { defaultLanguageTag: "string", languageTags: ["string"] }, []],
  ["groups", group, []], ["group", group, ["groups"]], ["sets", set, ["groups"]],
  ["set", { ...set, createdDateTime: date }, ["groups", "sets"]], ["terms", term, fromSet],
  ["children", term, fromTerm], ["term", termDetail, fromTerm], ["groupTerm", termDetail, fromTerm],
  ["relations", relationship, fromSet], ["termRelations", relationship, fromTerm],
]) add(base + key, "TermStore.Read.All", fields, path.map(p => base + p), "beta");
const site = ["sharepoint.sites.root", "sharepoint.taxonomy.groups", "sharepoint.taxonomy.sets", "sharepoint.taxonomy.set", "sharepoint.taxonomy.terms"];
const branch = "sharepoint.taxonomy.branch";
add(branch, "TermStore.Read.All", term, site);
add("sharepoint.taxonomy.descendant", "TermStore.Read.All", termDetail, [...site, branch]);
add("sharepoint.taxonomy.branchRelations", "TermStore.Read.All", relationship, [...site, branch]);

add("teams.associatedTeams", "Team.ReadBasic.All", name);
add("teams.myChatMembers", "Chat.ReadBasic", { displayName: nullable("string"), roles: [nullable("string")] }, ["teams.chatViews"]);
add("teams.myChannelAccess", "ChannelMember.Read.All", { value: "boolean" }, ["teams.joined", "teams.channels"]);
add("tasks.todo.attachmentText", "Tasks.Read", { text: "string" }, ["tasks.todo.lists", "tasks.todo.tasks", "tasks.todo.attachments"]);
add("tasks.planner.requirements", "Tasks.Read", {
  approvalRequired: nullable("boolean"),
  checklist: nullable([{ title: nullable("string"), isChecked: nullable("boolean"), required: nullable("boolean"), lastModifiedDateTime: nullable("string") }]),
  references: nullable([{ alias: nullable("string"), type: nullable("string"), lastModifiedDateTime: nullable("string") }]),
}, ["tasks.planner.assigned"], "beta");
const listing = ["files.drives.list", "files.drive.root.children.list"];
add("files.sharing.status", "Files.Read", { id: "driveItemId", sharedIndicator: "boolean" }, listing);
add("files.sharing.roles", "Files.Read", { roles: ["string"] }, [...listing, "files.sharing.status"], "beta");

const byId = new Map(release.rights.map(r => [r.id, r]));
const picks = ids => ids.map(id => {
  assert.ok(byId.has(id), id);
  return byId.get(id);
});
const catalog = [...release.rights, programRight, ...release.programRights];
const grant = rights => ({ rev: "synthetic", rights, eligible: rights.map(r => ({ ...r, status: "on" })), recheck() {} });
const select = (rights, language) => renderChoices({}, rights, { language, selected: [], pending: [] });

test("reviewed navigation paths pin exact scopes, responses and direct read authority", async () => {
  const ids = new Set(rows.map(r => r.id));
  assert.equal(rows.length, 51);
  assert.equal(ids.size, rows.length);
  const all = grant(catalog);
  const supported = release.allowedPrograms(all);
  const searched = searchOperation(all, release.reads).sources.map(s => s.op);
  for (const { id, fields, scope, path, version } of rows) {
    const contract = release.reads.find(r => r.right.id === id);
    assert.ok(contract, id);
    const { right, transport } = contract;
    assert.deepEqual([right.effect, right.revision, right.scopes, transport.method, transport.version],
      ["read", priorGlobalTerms.has(id) ? "2" : "1", [scope], "GET", version], id);
    assert.deepEqual(JSON.parse(transport.projection), fields, id);
    assert.equal(programSupported(contract), false, id);
    assert.ok(!supported.has(id) && !searched.includes(id) && !release.canPropose(all, id), id);
    const minimal = picks([...path, id]);
    assert.ok(release.canRead(grant(minimal), id), id);
    for (const missing of minimal) {
      const reduced = minimal.filter(r => r !== missing);
      assert.ok(!release.canRead(grant(reduced), id), id + " without " + missing.id);
      assert.ok(!select(reduced, "en").includes('value="' + id + '"'), id);
      await assert.rejects(release.discovery.discover(grant(reduced), { op: id }, {}), { code: "unavailable" });
    }
    for (const change of [{ revision: "stale" }, { scopes: ["Files.ReadWrite"] }, { limits: "stale" }]) {
      assert.ok(!release.canRead(grant([...picks(path), { ...right, ...change }]), id), id);
    }
  }
  for (const id of ["teams.myLocale", "files.textDownload"]) assert.ok(!byId.has(id));
  assert.ok(!release.delegatedScopes.includes("UserTeamwork.Read"));
});

for (const locale of locales) {
  test("new navigation choices disclose scope, content and temporary references in " + locale, async () => {
    for (const { id, fields, scope, path } of rows) {
      const minimal = picks([...path, id]);
      const choice = byId.get(id);
      const { label, description } = describeChoice(choice, locale);
      assert.ok(groupChoice(choice, locale).separate && choice.readChoice.separate);
      const html = select(minimal, locale);
      const input = html.match(/<input [^>]*name="right"[^>]*>/g).find(row => row.includes('value="' + id + '"'));
      assert.match(input, /data-access="individual"/);
      assert.doesNotMatch(input, /\schecked\b/);
      assert.ok(html.includes(label) && html.includes(description) && html.includes(scope), id);
      assert.equal(/temporary reference|referencia temporal|一時参照/.test(description), !!fields.id, id);
      const content = "title" in fields || id.startsWith("tasks.");
      assert.equal(choice.readChoice.content, content, id);
      assert.equal(/untrusted|confianza|信頼できない/.test(description), content, id);
      if (/^onenote\.(sites|groups)\./.test(id)) assert.match(label, /OneNote/);
      const result = await release.discovery.discover(grant(minimal), { op: id, locale }, {});
      assert.ok(result.includes(label) && result.includes("requires " + id + " " + scope), id);
      assert.doesNotMatch(result, /^js |https?:\/\/graph\.microsoft\.com/m);
    }
  });
}

test("approving existing scopes leaves prior grants intact and never adds navigation implicitly", async t => {
  const f = fixture(t);
  t.after(() => f.db.db.close());
  const added = new Set(rows.map(row => row.id));
  const ids = rights => rights.map(r => r.id).sort();
  // A later detail read cannot have existed without its earlier selector.
  const earlier = catalog.filter(r => !added.has(r.id));
  const previous = reachable(earlier, "eligible");
  assert.deepEqual(ids(earlier.filter(r => !previous.includes(r))), [
    "onenote.groups.resource", "onenote.groups.text", "onenote.sites.resource", "onenote.sites.text",
  ]);
  assert.deepEqual(new Set(previous.flatMap(r => r.scopes)), new Set(catalog.flatMap(r => r.scopes)));
  Object.assign(f.options, { rights: previous, choiceAssets, renderChoices, describeChoice, groupChoice, review });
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

test("exact names, item metadata and a shared library cannot replace an owner-drive listing", async () => {
  const withoutRootListing = catalog.filter(r => r.id !== "files.drive.root.children.list");
  const restricted = grant(withoutRootListing);
  for (const id of ["files.drive.root.byName.get", "files.drive.item.get", "files.teams.browse", "files.shared.browse", "files.sharepoint.browse"]) {
    assert.ok(release.canRead(restricted, id), id);
  }
  const html = select(withoutRootListing, "en");
  for (const id of ["files.sharing.status", "files.sharing.roles"]) {
    assert.ok(!release.canRead(restricted, id));
    assert.ok(!html.includes('value="' + id + '"'));
    await assert.rejects(release.discovery.discover(restricted, { op: id }, {}), { code: "unavailable" });
  }
});

test("global terms need fresh parent proof after upgrade and after rollback", async t => {
  const f = fixture(t);
  t.after(() => f.db.db.close());
  const ids = ["languages", "groups", "group", "sets", "set", "terms"].map(name => base + name);
  const current = picks(ids);
  const previous = current.map(right => priorGlobalTerms.has(right.id)
    ? { ...right, revision: "1", limits: priorGlobalTerms.get(right.id) } : right);
  for (const [id, limits] of priorGlobalTerms) {
    assert.notEqual(byId.get(id).limits, limits);
    for (const patch of [{ limits }, { revision: "1" }]) {
      const changed = current.map(right => right.id === id ? { ...right, ...patch } : right);
      assert.equal(release.canRead(grant(changed), id), false);
    }
  }
  assert.ok(!release.canRead(grant(previous), base + "terms"));
  assert.ok(release.canRead(grant(current), base + "terms"));
  const configure = rights => {
    f.options.rights = rights;
    f.restart();
  };
  const inspect = async account => (await (await f.call(account.access_token)).json()).rights.sort();
  const retained = [base + "languages"];
  const scopes = ["TermStore.Read.All"];
  Object.assign(f.tenant, { rights: ids, approved: scopes, reviewed: scopes });
  configure(previous);
  const original = await f.connect(ids);
  configure(current);
  assert.deepEqual(await inspect(original), retained);
  configure(previous);
  assert.deepEqual(await inspect(original), retained);
  configure(current);
  const approved = await f.connect(ids);
  assert.deepEqual(await inspect(approved), ids.toSorted());
  configure(previous);
  assert.deepEqual(await inspect(approved), retained);
  configure(current);
  assert.deepEqual(await inspect(approved), retained);
});
