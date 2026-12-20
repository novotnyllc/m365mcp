import assert from "node:assert/strict";
import test from "node:test";
import { fixture } from "@m365mcp/broker/test/flow.mjs";
import { pendingCalendarReads } from "@m365mcp/graph/src/reads/calendar.ts";
import { locationReads } from "@m365mcp/graph/src/reads/file-locations.ts";
import { resourceReads } from "@m365mcp/graph/src/reads/onenote.ts";
import { pendingSiteReads } from "@m365mcp/graph/src/reads/sharepoint.ts";
import { pendingTeamsReads } from "@m365mcp/graph/src/reads/teams.ts";
import { describeChoice, renderChoices } from "../src/consent.ts";
import { programSupported } from "../src/program-policy.ts";
import { readChoices } from "../src/read-choices.ts";
import { compileSelection } from "../src/registration.ts";
import { release } from "../src/release-selection.ts";

const reads = [...pendingCalendarReads, ...resourceReads, ...pendingSiteReads, ...pendingTeamsReads];
const content = new Set(["calendar.personal.reminders", "onenote.resource", "onenote.sharedResource", "teams.myChatMessage"]);

test("scoped calendar, page, site and Teams reads stay outside presets and programs", () => {
  const choices = renderChoices({}, release.rights, { selected: [], language: "en", pending: [] }).match(/<input [^>]*>/g);
  for (const read of reads) {
    const id = read.right.id;
    assert.ok(release.reads.includes(read), id);
    assert.equal(release.programReads.includes(read), false, id);
    assert.equal(programSupported(read), false, id);
    const right = release.rights.find(item => item.id === id);
    assert.equal(right.readChoice.separate, true, id);
    assert.equal(right.readChoice.content, content.has(id), id);
    const input = choices.find(item => item.includes(`name="right" value="${id}"`));
    assert.match(input, /data-access="individual"/, id);
    assert.doesNotMatch(input, / checked\b/, id);
    const details = ["en", "es", "ja"].map(locale => describeChoice(right, locale));
    for (const key of ["label", "description"]) {
      assert.equal(new Set(details.map(record => record[key])).size, 3, id);
      assert.ok(details.every(record => record[key]?.length), id);
    }
    if (resourceReads.includes(read)) {
      assert.match(details[0].description, /JPEG.*not decoded.*untrusted/);
      assert.match(details[1].description, /JPEG.*decodifica.*confianza/);
      assert.match(details[2].description, /JPEG.*デコード.*保証/);
    }
  }
});

test("a tag cannot select its membership, and a chat history cannot select its text", () => {
  for (const [id, required] of [
    ["teams.tags", ["teams.joined"]],
    ["teams.tag", ["teams.joined", "teams.tags"]],
    ["teams.tagMembers", ["teams.joined", "teams.tags"]],
    ["teams.tagMember", ["teams.joined", "teams.tags", "teams.tagMembers"]],
    ["teams.myChatMessage", ["teams.chatViews", "teams.myChatMessages"]],
  ]) {
    const right = release.rights.find(r => r.id === id);
    assert.deepEqual(right.requiresAny, required.map(op => [op]));
    if (id.startsWith("teams.tag")) assert.deepEqual(right.scopes, ["TeamworkTag.Read"]);
  }
});

test("library metadata needs a verified parent, separate consent and a direct call", () => {
  const parents = new Map([
    ["files.teams", "teams.joined"],
    ["files.shared", "mail.groups.memberships"],
    ["files.sharepoint", "sharepoint.sites.get"],
  ]);
  const chain = release.reads.filter(item => [...verified, ...libraryIds].includes(item.right.id));
  assert.doesNotThrow(() => compileSelection({ reads: chain, changes: [] }));
  for (const read of locationReads) {
    const [right] = readChoices([read]);
    assert.equal(right.readChoice.separate, true);
    assert.equal(right.readChoice.content, false);
    assert.deepEqual(right.scopes, ["Files.Read"]);
    assert.deepEqual(right.requiresAny[0], [parents.get(read.operation.topic)]);
    const impact = ["en", "es", "ja"].map(locale => describeChoice(right, locale).description);
    assert.match(impact[0], /sharing links/);
    assert.match(impact[1], /enlaces/);
    assert.match(impact[2], /リンク/);
    assert.ok(!programSupported(read));
    assert.ok(release.reads.includes(read));
    const grant = { rights: [...release.rights, ...release.programRights] };
    assert.ok(!release.allowedPrograms(grant).has(right.id));
    const withoutParent = chain.filter(item => item.right.id !== parents.get(read.operation.topic));
    assert.throws(() => compileSelection({ reads: withoutParent, changes: [] }), /unreachable/);
    assert.equal(release.canRead({ rights: grant.rights.filter(r => r.id !== parents.get(read.operation.topic)) }, right.id), false);
    assert.equal(release.canRead(grant, right.id), true);
  }
});

const libraryIds = locationReads.map(c => c.right.id);
const verified = ["teams.joined", "mail.groups.memberships", "sharepoint.sites.root", "sharepoint.sites.get"];

test("adding and rolling back library permissions cannot broaden an existing parent grant", async t => {
  assert.deepEqual(libraryIds, ["files.teams.libraries", "files.shared.library", "files.sharepoint.libraries",
    "files.sharepoint.default", "files.teams.root", "files.shared.root", "files.sharepoint.root"]);
  const f = fixture(t);
  t.after(() => f.db.db.close());
  const before = release.rights.filter(r => !libraryIds.includes(r.id));
  Object.assign(f.options, { rights: before, renderChoices, describeChoice });
  Object.assign(f.tenant, { rights: before.map(r => r.id), reviewed: release.delegatedScopes, approved: release.delegatedScopes });
  f.restart();
  const inspect = async grant => (await (await f.call(grant.access_token)).json()).rights.sort();
  const original = await f.connect(verified);
  assert.deepEqual(await inspect(original), verified.toSorted());
  f.options.rights = release.rights;
  f.tenant.rights = release.rights.map(r => r.id);
  f.restart();
  assert.deepEqual(await inspect(original), verified.toSorted());
  const available = renderChoices({}, release.rights, { selected: verified, language: "en", pending: [] });
  for (const id of libraryIds) {
    const input = available.match(/<input [^>]*>/g).find(tag => tag.includes(`value="${id}"`));
    assert.match(input, /data-access="individual"/);
    assert.doesNotMatch(input, / checked\b/);
  }
  for (const id of libraryIds.filter(id => id.endsWith(".root"))) {
    assert.ok((await (await f.review([...verified, id])).text()).includes('role="alert"'));
  }
  const fresh = await f.connect([...verified, ...libraryIds]);
  assert.deepEqual(await inspect(fresh), [...verified, ...libraryIds].sort());
  f.options.rights = before;
  f.tenant.rights = before.map(r => r.id);
  f.restart();
  assert.deepEqual(await inspect(fresh), verified.toSorted());
  f.options.rights = release.rights;
  f.tenant.rights = release.rights.map(r => r.id);
  f.restart();
  assert.deepEqual(await inspect(fresh), verified.toSorted());
});

test("library operations cannot reuse an unrelated location or unverified site", () => {
  for (const [library, root] of [
    ["files.teams.libraries", "files.teams.root"],
    ["files.shared.library", "files.shared.root"],
    ["files.sharepoint.libraries", "files.sharepoint.root"],
    ["files.sharepoint.default", "files.sharepoint.root"],
  ]) {
    const rights = release.rights.filter(r => [...verified, library, root].includes(r.id));
    assert.ok(release.canRead({ rights }, root));
    for (const id of libraryIds.filter(id => id.endsWith(".root") && id !== root)) {
      const other = release.rights.find(r => r.id === id);
      assert.ok(!release.canRead({ rights: [...rights, other] }, id));
    }
    if (root === "files.sharepoint.root") {
      assert.ok(!release.canRead({ rights: rights.filter(r => r.id !== "sharepoint.sites.get") }, root));
    }
  }
});

test("library navigation never follows from existing top-level metadata grants", async t => {
  const oldIds = [...verified, ...libraryIds];
  const newIds = ["teams", "shared", "sharepoint"].flatMap(origin =>
    ["browse", "children", "get"].map(action => "files." + origin + "." + action));
  const all = release.rights.filter(r => [...oldIds, ...newIds].includes(r.id));
  const f = fixture(t);
  t.after(() => f.db.db.close());
  Object.assign(f.tenant, { rights: all.map(r => r.id), reviewed: release.delegatedScopes, approved: release.delegatedScopes });
  Object.assign(f.options, { rights: all.filter(r => oldIds.includes(r.id)), renderChoices, describeChoice });
  f.restart();
  const old = await f.connect(oldIds);
  f.options.rights = all;
  f.restart();
  const inspect = async grant => (await (await f.call(grant.access_token)).json()).rights.sort();
  assert.deepEqual(await inspect(old), oldIds.toSorted());
  const browse = "files.teams.browse", children = "files.teams.children", detail = "files.teams.get";
  for (const id of [children, detail]) {
    const incomplete = await f.review([...oldIds, "files.shared.browse", id]);
    assert.ok((await incomplete.text()).includes('role="alert"'));
  }
  const selected = [...oldIds, browse, children];
  const grant = await f.connect(selected);
  assert.deepEqual(await inspect(grant), selected.toSorted());
  const rights = all.filter(r => selected.includes(r.id));
  for (const id of newIds) assert.equal(release.canRead({ rights }, id), selected.includes(id), id);
  f.options.rights = all.filter(r => oldIds.includes(r.id));
  f.restart();
  assert.deepEqual(await inspect(grant), oldIds.toSorted());
});
