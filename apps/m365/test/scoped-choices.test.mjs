import assert from "node:assert/strict";
import test from "node:test";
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

test("team, group and site library reads require separate protected parents and stay out of release", () => {
  const parents = new Map([
    ["files.teams", "teams.joined"],
    ["files.shared", "mail.groups.memberships"],
    ["files.sharepoint", "sharepoint.sites.get"],
  ]);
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
    assert.ok(!release.reads.includes(read));
    assert.throws(() => compileSelection({ reads: [...release.reads, read], changes: [] }), /Unreviewed registration/);
  }
});
