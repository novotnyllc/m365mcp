import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { template } from "./docs.ts";
import { platformEvidence } from "./eligibility-platform.ts";
import { requestKey } from "./eligibility-restrictions.ts";
import type { Evidence, Source } from "./families.ts";

type Operation = Extract<Source, { kind: "operation" }>;

// Same canonical [requestBody, responses] fingerprint as the catalog. A
// generated count returns an OData scalar even when its sibling returns IDs.
const countSchema = createHash("sha256").update(JSON.stringify([null, {
  "2XX": { $ref: "#/components/responses/ODataCountResponse" },
  "4XX": { $ref: "#/components/responses/error" },
  "5XX": { $ref: "#/components/responses/error" },
}])).digest("hex");

const administration = new Map([
  ["/teams", { operation: "teams.GetCount-ff25", list: "teams.team.ListTeam", type: "team", slug: "teams-list",
    scopes: ["Team.ReadBasic.All", "TeamSettings.Read.All", "TeamSettings.ReadWrite.All"] }],
  ["/teamwork/deletedTeams", { operation: "teamwork.deletedTeams.GetCount-c07f", list: "teamwork.ListDeletedTeams",
    type: "deletedTeam", slug: "teamwork-list-deletedteams", scopes: ["Team.ReadBasic.All"] }],
  ["/teamwork/workforceIntegrations", { operation: "teamwork.workforceIntegrations.GetCount-5b5b",
    list: "teamwork.ListWorkforceIntegrations", type: "workforceIntegration", slug: "workforceintegration-list",
    scopes: ["WorkforceIntegration.Read.All", "WorkforceIntegration.ReadWrite.All"] }],
]);

// The product boundary is about the subject counted. The list page verifies
// the target. It makes no statement about permission to request /$count.
function administrativeCount(input: Evidence, row: Operation, list: Operation, item: string) {
  const review = administration.get(list.path);
  if (!review || row.topic !== "Teams" || row.operationId !== review.operation || list.operationId !== review.list ||
      row.documentation.length || row.scopes.length || !input.resourcePages || input.operationEvidence?.get(row.id)?.url) return;
  assert.equal(item, "microsoft.graph." + review.type, "review count subject");
  assert.deepEqual(list.documentation, [review.slug], "review count target page");
  assert.deepEqual(list.scopes, review.scopes, "review count target permissions");
  const { resource, api, exclusion } = platformEvidence(input, row);
  api(review.slug, "GET " + list.path, review.scopes);
  if (review.type === "workforceIntegration") {
    resource("workforceintegration", "(../api/workforceintegration-list.md)", "API version for the callback URL.");
    return exclusion("Counting workforce integration configurations concerns Shifts integration administration.");
  }
  if (review.type === "team") {
    resource("team", "[List all teams in an organization](../api/teams-list.md)");
  } else {
    resource("teamwork", "A container for the range of Microsoft Teams functionalities that are available for the organization.",
      "(../api/teamwork-list-deletedteams.md)|[deletedTeam](../resources/deletedteam.md) collection");
  }
  return exclusion("This count targets the organization's " + (review.type === "team" ? "team" : "deleted team") +
    " inventory, outside the user's team and channel tasks.");
}

function directPages(input: Evidence, row: Source, path: string) {
  const pages = row.kind === "operation" ? row.documentation : [row.documentation];
  const request = template("GET", path);
  return pages.map(slug => row.version + ":api/" + slug + ".md")
    .filter(page => input.apiRequests?.get(page)?.has(request));
}

// Never infer the status of a count from the status of a list. The full
// inventory is only an index of potential evidence, including lists already
// mapped to transports. Only the unresolved count can receive a finding.
export function countReview(input: Evidence, inventory: readonly Source[], documented: ReadonlySet<string>) {
  const lists = new Map<string, Operation>();
  for (const row of inventory) {
    if (row.kind !== "operation" || row.method !== "GET" || row.body || row.path.endsWith("/$count")) continue;
    const key = row.version + " " + row.path;
    assert(!lists.has(key), "ambiguous count sibling " + key);
    lists.set(key, row);
  }

  return (row: Source) => {
    if (row.method !== "GET" || !row.path?.endsWith("/$count")) return;
    const direct = directPages(input, row, row.path);
    const request = requestKey(row.version, "GET " + row.path);
    const evidence = [...direct];
    const pending = (reason: string) => ({ kind: "pending" as const, reason, evidence: evidence.join(", ") });
    const supported = direct.length && direct.some(page => !input.unsupported?.has(page) && input.pageScopes.get(page)?.length);
    const reference = "The count has a documented request and delegated candidates. Verify the target identity and permission conditions for this count.";
    if (row.kind === "documentation") return supported ? pending(reference) : undefined;
    if (row.body || input.groupSchemas?.get(row.id) !== countSchema || !input.models) return;
    const path = row.path.slice(0, -"/$count".length);
    const list = lists.get(row.version + " " + path);
    if (!list || list.topic !== row.topic || list.id !== list.version + ":" + list.operationId) return;
    const model = input.models.get(list.id);
    const item = model?.collection;
    if (!item || !/^microsoft\.graph\.[\w.]+$/.test(item) || model.response !== item + "CollectionResponse" ||
        model.target !== model.response || input.models.get(row.id)?.parent !== model.response) return;

    const explicit = documented.has(request);
    if (!explicit) {
      const excluded = administrativeCount(input, row, list, item);
      if (excluded) return excluded;
    }
    evidence.push(list.id);
    if (supported) return pending(reference);
    if (explicit || row.documentation.length || row.scopes.length || input.operationEvidence?.get(row.id)?.url) return;
    const pages = directPages(input, list, path);
    evidence.push(...pages);
    const detail = pages.length && pages.every(p => input.unsupported?.has(p))
      ? "The list pages explicitly deny work-account delegation."
      : pages.some(p => input.pageScopes.get(p)?.length)
        ? "The list has delegated candidates."
        : "A typed list alone establishes neither count support nor access.";
    const header = row.parameters.includes("ConsistencyLevel") ? " Check the ConsistencyLevel header." : "";
    return pending("The generated count targets the cited " + item + " collection. " + detail +
      " Verify /$count support and delegated authorization separately." + header);
  };
}
