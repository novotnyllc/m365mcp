import assert from "node:assert/strict";
import test from "node:test";
import { documentationSource, type Evidence } from "./families.ts";
import { driveFeedConflicts } from "./eligibility-drive-feeds.ts";
import { resolutions } from "./areas/files.ts";

function fixture() {
  const operationEvidence: NonNullable<Evidence["operationEvidence"]> = new Map();
  const apiRequests: NonNullable<Evidence["apiRequests"]> = new Map();
  const input: Evidence = { sources: [], operationEvidence, apiRequests, pageScopes: new Map() };
  const pages = new Map<string, string>();
  for (const [v, view] of [["beta", "beta"], ["v1.0", "1.0"]] as const) {
    for (const name of ["recent", "sharedWithMe"]) {
      const slug = "drive-" + name.toLowerCase();
      const request = "GET /me/drive/" + name;
      const operationId = "drives.drive." + name;
      const id = v + ":" + operationId;
      input.sources.push(documentationSource(v, slug, ["Files.Read"], { topic: "Files", subgroup: "", request }),
        { kind: "operation", id, version: v, operationId, method: "GET", path: "/drives/{drive-id}/" + name + "()",
          topic: "Files", subgroup: "", grouped: [], scopes: [], documentation: [], selector: "", unusual: false,
          body: false, parameters: [] });
      operationEvidence.set(id, { url: "https://learn.microsoft.com/graph/api/" + slug + "?view=graph-rest-" + view,
        removalDate: "2027-11-01", retirement: "2025-11/Removal",
        description: "This API is deprecated and will stop returning data after November, 2027." });
      apiRequests.set(v + ":api/" + slug + ".md", new Set([request]));
      const stop = id === "v1.0:drives.drive.recent" ? "stops" : "will stop";
      pages.set(v + slug, "The **" + name + "** API is deprecated and will operate in a degraded state until November, 2026, after which it " +
        stop + " returning data.");
    }
  }
  const decisions = input.sources.map(({ id: sourceId }) => ({ sourceId, kind: "pending", evidence: "", reason: "" }));
  const check = () => driveFeedConflicts(input, decisions, (v, slug) => pages.get(v + slug) ?? "");
  return { decisions, check, operationEvidence, pages, input };
}

test("both drive functions remain unresolved on both distinct selectors and versions", () => {
  const { decisions, check } = fixture();
  check();
  assert.equal(decisions.length, 8);
  for (const d of decisions) {
    assert.equal(d.kind, "pending");
    assert.ok(!resolutions.some(r => r.sourceId === d.sourceId));
    const v = d.sourceId.split(":")[0];
    const feed = d.sourceId.includes("recent") ? "recent" : "sharedWithMe";
    assert.equal(d.evidence, v + ":api/drive-" + feed.toLowerCase() + ".md, " + v + ":drives.drive." + feed + "#x-ms-deprecation/2025-11/Removal");
    assert.match(d.reason, /November 2026.*2027-11-01.*November 2027/);
  }
});

test("each selector must be present and pending with its own conflicting dates and linked version", () => {
  for (const [i, d] of fixture().decisions.entries()) {
    const f = fixture();
    f.decisions[i]!.kind = "excluded";
    assert.throws(f.check, /conflicting drive feed/);
    f.decisions[i]!.kind = "pending";
    f.input.sources.splice(i, 1);
    assert.throws(f.check, /drive feed selectors/);
    const g = fixture();
    const notice = g.operationEvidence.get(d.sourceId);
    if (notice) {
      notice.url = notice.url?.replace(/view=.*/, "view=other") ?? "";
      assert.throws(g.check, /drive feed deprecation/);
    } else {
      g.pages.delete(d.sourceId.replace(":api/", "").split(".md#")[0]!);
      assert.throws(g.check, /drive feed reference/);
    }
  }
});
