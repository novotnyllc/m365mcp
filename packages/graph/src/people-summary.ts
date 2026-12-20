import type { ReadSpec } from "./contracts.ts";
import { GraphError, object } from "./mail.ts";
import { checkFacetLabels } from "./people-facets.ts";

const names = [{ displayName: "string" }] as const;
const summary = {
  method: "GET", version: "beta", effect: "read", paging: "single", revision: "1", documentation: "profile-get",
  fields: { names, skills: names },
} as const;
const self = { ...summary, op: "people.profile.summary", topic: "people.profile", target: "me", scope: "User.Read",
  path: "/me/profile", operationId: "me.GetProfile" } as const;
const colleague = {
  ...summary, op: "people.colleague.summary", topic: "people.colleague", target: "users", scope: "User.Read.All",
  path: "/users/{user-id}/profile", operationId: "users.GetProfile", sharedResource: "people",
  args: { userId: "guid" }, ids: { "user-id": "userId" },
  consumes: { userId: { kind: "people.member", from: ["people.directory.member"] } },
} as const;

export function profileSummarySpecs() { return structuredClone([self, colleague] as const); }

// These profile instructions require the header even on a bodyless GET.
// Limit the change to the reviewed new choices, keeping existing grants intact.
const json = new Set([self.op, colleague.op, "people.colleague.account.select", "people.colleague.names.select",
  "people.colleague.names.detail", "people.colleague.skills.select", "people.colleague.skills.detail"]);
export function profileContentType(op: string) {
  return json.has(op) ? "application/json" : undefined;
}

export function profileSummaryPolicy(spec: ReadSpec) {
  if (spec.op !== self.op && spec.op !== colleague.op && spec.documentation !== "profile-get" &&
      !/^\/(?:me|users\/[^/]+)\/profile$/i.test(spec.path)) return;
  const expected = spec.op === self.op ? self : colleague;
  const { label: _label, example: _example, terms: _terms, description: _description, source: _source, ...wire } = spec;
  if (Object.keys(wire).length !== Object.keys(expected).length ||
      !Object.entries(expected).every(([key, value]) => JSON.stringify(Reflect.get(wire, key)) === JSON.stringify(value))) {
    throw new Error("Invalid profile summary");
  }
  const peer = expected === colleague;
  const fields = peer ? "displayName,allowedAudiences" : "displayName";
  return { select: "id", expand: "names($select=" + fields + "),skills($select=" + fields + ")", maxEntries: 10, peer };
}

export function checkProfileSummary(row: unknown, policy: NonNullable<ReturnType<typeof profileSummaryPolicy>>) {
  if (!object(row) || (row["@odata.type"] !== undefined && row["@odata.type"] !== "#microsoft.graph.profile") ||
      Object.keys(row).some(k => k.endsWith("@odata.nextLink") || k.endsWith("@odata.deltaLink"))) {
    throw new GraphError("provider_error");
  }
  for (const [key, type] of [["names", "personName"], ["skills", "skillProficiency"]] as const) {
    const entries = row[key];
    if (!Array.isArray(entries) || entries.length > policy.maxEntries) throw new GraphError("provider_error");
    for (const entry of entries) {
      if (!object(entry) || typeof entry.displayName !== "string" || !entry.displayName.trim() ||
          (entry["@odata.type"] !== undefined && entry["@odata.type"] !== "#microsoft.graph." + type) ||
          ["@removed", "error", "@odata.nextLink", "@odata.deltaLink"].some(field => Object.hasOwn(entry, field))) {
        throw new GraphError("provider_error");
      }
      if (policy.peer && entry.allowedAudiences !== "organization" && entry.allowedAudiences !== "everyone") {
        throw new GraphError("unavailable");
      }
      checkFacetLabels({ id: entry.id, displayName: entry.displayName });
    }
  }
}
