import assert from "node:assert/strict";
import { locationReads } from "../../packages/graph/src/reads/onenote-locations.ts";
import type { sharedMailEvidence } from "./resolution-shared-mail.ts";

const contracts = new Map(locationReads.map(({ transport }) => [transport.id, transport]));
const parents = {
  groups: { authority: "mail.groups.memberships", operationId: "me.ListMemberOf", path: "/me/memberOf",
    scope: "GroupMember.Read.All", documentation: "user-list-memberof", select: ["id", "groupTypes"], top: 999 },
  sites: { authority: "sharepoint.sites.get", operationId: "sites.site.GetSite", path: "/sites/{site-id}",
    scope: "Sites.Read.All", documentation: "site-get", select: ["id", "sharepointIds", "isPersonalSite"] },
};

// A directory or site lookup proves location only. The actual OneNote GET
// must independently cite its own reference page and delegated permission.
export const noteLocationEvidence: typeof sharedMailEvidence = (t, source, registry, lookup, pages) => {
  const p = JSON.parse(t.preconditions);
  const expected = contracts.get(t.id);
  if (!expected) {
    assert(!p.noteLocation && !/^onenote\.(?:groups|sites|me)\./.test(t.id), "unknown OneNote location");
    return;
  }
  assert.deepEqual(t, expected, "OneNote location contract drift");
  assert(source.topic === "OneNote" && source.id === "v1.0:" + t.operationId && source.kind === "operation" &&
    source.method === "GET" && !source.body && source.path === t.path && source.selector === t.target &&
    t.scope === "Notes.Read.All" && t.authority === t.id && t.version === "v1.0" && t.effect === "read");
  const required = [
    ...Object.keys(p.ids ?? {}), p.noteLocation.recent ? "includePersonalNotebooks" : "$select",
    ...(p.noteLocation.query ? ["$expand"] : []), ...(t.paging === "page" ? ["$top", "$skip"] : []),
  ];
  assert(required.every(param => source.parameters.includes(param) ||
    param.startsWith("$") && source.parameters.includes("#/components/parameters/" + param.slice(1))),
  "missing OneNote selector or paging evidence");
  if (t.target === "me") {
    assert(!p.consumes && !p.noteLocation.helpers && !p.produces);
    return [];
  }
  assert(t.target === "groups" || t.target === "sites");
  const site = t.target === "sites";
  const parent = parents[t.target];
  const issuer = registry.get(parent.authority);
  assert(issuer?.authority === parent.authority && issuer.scope === parent.scope && issuer.method === "GET" &&
    issuer.path === parent.path && issuer.operationId === parent.operationId && issuer.version === "v1.0" &&
    issuer.documentation === parent.documentation, "missing notebook location producer");
  const rules = JSON.parse(issuer.preconditions);
  const kind = site ? "sharepoint.site" : "mail.group";
  assert(rules.produces?.kind === kind && (site ? rules.tenantSite : rules.groupMail));
  assert.deepEqual(p.consumes[site ? "siteId" : "groupId"], { kind, from: [parent.authority] });
  assert.deepEqual(p.noteLocation.helpers, [{ ...parent, version: "v1.0", method: "GET", body: null, consumer: t.operationId }]);
  const key = "v1.0:" + parent.operationId;
  const location = lookup(key);
  const page = "v1.0:api/" + parent.documentation + ".md";
  assert(location?.group.status === "review" && location.group.effect === "read" &&
    location.source.id === key && location.source.kind === "operation" && location.source.path === parent.path &&
    location.source.method === "GET" && location.source.documentation.includes(parent.documentation) &&
    location.source.scopes.includes(parent.scope) && (pages.get(page + "#" + key) ?? pages.get(page))?.includes(parent.scope),
  "missing notebook location evidence");
  return [key];
};
