import assert from "node:assert/strict";
import type { Evidence, Source } from "./families.ts";
import { platformEvidence } from "./eligibility-platform.ts";
import { requestKey } from "./eligibility-restrictions.ts";
import { assertSurvivingTasks, verifyRoutes } from "./eligibility-routes.ts";

const feeds = [
  ["shared", "sharedInsight", "documents shared with or by the user"],
  ["used", "usedInsight", "the latest documents viewed and modified by a user"],
  ["trending", "trending", "documents trending around a user"],
] as const;
type Feed = typeof feeds[number];
type Rule = { root: string; parent: string; target?: string; feed?: Feed };
const routes = new Map<string, string>();
const rules = new Map<string, Rule>();
const conflicts = new Set<string>();
const keep = new Map<string, string[]>();

for (const version of ["beta", "v1.0"]) {
  for (const [root, owner, sharedCount, usedCount] of [
    ["/me", "me", "32da", "c703"], ["/users/{user-id}", "users", "bfe2", "d5af"],
  ] as const) {
    const prefix = version + ":" + owner + ".";
    function add(method: string, suffix: string, operation: string, rule: Rule, tasks: string[] = []) {
      const id = prefix + operation;
      const key = version + " " + method + " " + root + "/insights" + suffix;
      assert(!routes.has(key) && !rules.has(id));
      routes.set(key, id);
      rules.set(id, rule);
      if (method === "GET") conflicts.add(id);
      else keep.set(id, [...tasks, "settings.GetItemInsights"].map(name => prefix + name));
    }
    for (const [method, action] of [["PATCH", "Update"], ["DELETE", "Delete"]] as const) {
      add(method, "", action + "Insights", { root, parent: "user", target: "itemInsights" },
        ["GetInsights", "insights.ListTrending", "insights.ListShared", "insights.ListUsed"]);
    }
    for (const feed of feeds) {
      const [name, type] = feed;
      const label = name.charAt(0).toUpperCase() + name.slice(1);
      const path = "/" + name;
      const item = path + "/{" + type + "-id}";
      const one = { root, feed, parent: "itemInsights", target: type };
      const collection = { ...one, target: type + "CollectionResponse" };
      const list = "insights.List" + label;
      add("POST", path, "insights.Create" + label, collection, [list]);
      add("PATCH", item, "insights.Update" + label, one, [list]);
      add("DELETE", item, "insights.Delete" + label, one, [list]);
      if (name === "trending") continue;
      const nav = "insights." + name + ".Get";
      const entity = { root, feed, parent: type, target: "entity" };
      add("GET", path, list, collection);
      add("GET", item, "insights.Get" + label, one);
      add("GET", path + "/$count", nav + "Count-" + (name === "shared" ? sharedCount : usedCount),
        { root, feed, parent: collection.target });
      add("GET", item + "/resource", nav + "Resource", entity);
      if (name === "shared") add("GET", item + "/lastSharedMethod", nav + "LastSharedMethod", entity);
    }
  }
}
verifyRoutes(routes, "91ca9ed2ecc0db11d26354fccc2641396341e693e6b22a87c6a29a643c945517");

export function insightDisposition(row: Source, input: Evidence, documented: ReadonlySet<string>) {
  const rule = rules.get(row.id);
  if (!rule) return;
  assert(row.kind === "operation" && row.topic === "Cross-workload review" &&
    routes.get(row.version + " " + row.method + " " + row.path) === row.id, "review insight route " + row.id);
  const model = input.models?.get(row.id);
  const graph = "microsoft.graph.";
  assert(model?.parent === graph + rule.parent && model.target === (rule.target && graph + rule.target),
    "review insight model " + row.id);
  const proof = platformEvidence(input, row);
  const resources = row.version + ":resources/";
  const root = input.resourcePages?.get(resources + "iteminsights.md");
  proof.readOnlyUserLink("insights", "itemInsights");
  proof.resource("iteminsights", "calculated using advanced analytics and machine learning techniques.");
  const request = "GET " + rule.root.replace("{user-id}", "{}") + "/insights/";
  for (const [name, type, description] of rule.feed ? [rule.feed] : feeds) {
    const reference = "insights-list-" + name;
    const slug = "insights-" + name;
    const relationship = "| " + name + " | [" + type + "](" + slug + ".md) collection | Calculated relationship that identifies ";
    assert(root?.replace(/ +/g, " ").includes(relationship + description), "review calculated relationship " + name);
    proof.resource(slug, "(../api/" + reference + ".md)");
    proof.api(reference, request + name, ["Sites.Read.All", "Sites.ReadWrite.All"]);
    if (row.method === "GET") {
      // Neither date establishes whether a particular selector still serves data.
      proof.resource(slug, "This API is deprecated and will stop returning data after November 2026.");
      const notice = input.operationEvidence?.get(row.id);
      assert(notice?.retirement === "2026-01/Removal" && notice.removalDate === "2028-01-01" &&
        notice.description === "This API is deprecated and will stop returning data after January, 2028.",
      "review conflicting insight retirement " + row.id);
      return {
        kind: "pending" as const,
        evidence: [resources + slug + ".md", row.version + ":api/" + reference + ".md",
          row.id + "#x-ms-deprecation/" + notice.retirement].join(", "),
        reason: "The " + name + " feed references say data returns stop after November 2026. OpenAPI specifies removal on " +
          "2028-01-01 and says after January 2028. Reconcile these notices and verify this selector before use.",
      };
    }
    proof.methods(slug, reference);
  }
  assert(!row.documentation.length && !row.scopes.length && !input.operationEvidence?.get(row.id)?.url &&
    !documented.has(requestKey(row.version, row.method + " " + row.path)), "review insight write reference " + row.id);
  if (row.method !== "DELETE") {
    const type = graph + (rule.feed?.[1] ?? "itemInsights");
    assert(model.request === type && model.response === type, "review insight write type " + row.id);
  }
  if (!rule.feed) {
    proof.resource("iteminsights", "## Properties\n\nNone.\n\n## Relationships");
    const rows = root?.split("## Relationships")[1]?.split("## JSON")[0]?.split("\n").filter(line => /^\|\s*[a-z]/.test(line));
    assert.equal(rows?.length, 3, "review item insights relationships");
  }
  return proof.exclusion("The generated " + row.method + " targets " + (rule.feed?.[1] ?? "the propertyless itemInsights container") +
    ". Graph marks user.insights read-only, calculates these relationships from activity and exposes list methods. File changes and user privacy settings are separate tasks.");
}

export function assertInsightTasks(decisions: readonly { sourceId: string; kind: string; transportId?: string }[]) {
  assertSurvivingTasks(decisions, keep);
  const held = decisions.filter(row => conflicts.has(row.sourceId));
  if (!held.length) return;
  assert(new Set(held.map(row => row.sourceId)).size === conflicts.size && held.every(row => row.kind === "pending" && !row.transportId),
    "reconcile insight cutoff evidence before changing feed coverage");
}
