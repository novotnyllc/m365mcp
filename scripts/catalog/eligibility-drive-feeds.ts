import assert from "node:assert/strict";
import type { Evidence } from "./families.ts";

// Each operation links to the same-version API page for that function. The
// page documents /me, not the explicit-drive overload. Reconcile the dates
// and verify each selector independently before changing either decision.
export function driveFeedConflicts(input: Evidence, decisions: readonly {
  sourceId: string; kind: string; evidence?: string; reason?: string;
}[], read: (version: string, slug: string) => string) {
  const sources = new Map(input.sources.map(s => [s.id, s]));
  const reviewed = new Map(decisions.map(d => [d.sourceId, d]));
  for (const version of ["v1.0", "beta"]) {
    for (const feed of ["sharedWithMe", "recent"]) {
      const slug = "drive-" + feed.toLowerCase();
      const page = version + ":api/" + slug + ".md";
      const request = "GET /me/drive/" + feed;
      const operation = version + ":drives.drive." + feed;
      const named = sources.get(operation);
      const self = sources.get(page + "#" + request);
      assert(named?.kind === "operation" && named.method === "GET" && named.path === "/drives/{drive-id}/" + feed + "()" &&
        self?.kind === "documentation" && self.request === request && self.documentation === slug &&
        self.version === version && named.version === version && self.topic === "Files" && named.topic === "Files",
      "review drive feed selectors " + operation);
      const notice = input.operationEvidence?.get(operation);
      const view = version === "v1.0" ? "1.0" : "beta";
      assert(notice?.url === "https://learn.microsoft.com/graph/api/" + slug + "?view=graph-rest-" + view &&
        notice.retirement === "2025-11/Removal" && notice.removalDate === "2027-11-01" &&
        notice.description === "This API is deprecated and will stop returning data after November, 2027.",
      "review drive feed deprecation " + operation);
      const text = read(version, slug);
      const end = version === "v1.0" && feed === "recent" ? "stops" : "will stop";
      assert(input.apiRequests?.get(page)?.has(request) &&
        text.includes("The **" + feed + "** API is deprecated and will operate in a degraded state until November, 2026, after which it " +
          end + " returning data."), "review drive feed reference " + page);
      for (const source of [self, named]) {
        const decision = reviewed.get(source.id);
        assert(decision?.kind === "pending", "resolve conflicting drive feed dates before closing " + source.id);
        decision.evidence = page + ", " + operation + "#x-ms-deprecation/" + notice.retirement;
        decision.reason = "The " + feed + " page says data returns stop after November 2026. OpenAPI names 2027-11-01 and says after November 2027. " +
          "Reconcile the dates and verify the /me and explicit-drive selectors independently.";
      }
    }
  }
}
