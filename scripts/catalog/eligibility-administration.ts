import assert from "node:assert/strict";
import type { Evidence, Source } from "./families.ts";
import { verifyRoutes } from "./eligibility-routes.ts";

const grants = new Map<string, string>();
const migrations = new Map<string, string>();
const places = new Map<string, string>();
const update = ["PATCH", "DELETE"];
for (const version of ["v1.0", "beta"]) {
  // The pinned graph exposes different navigation through joined teams and
  // template definitions. These rules address the app grants and migration
  // methods themselves, never all content beneath those parents.
  const teams = version === "beta" ? [
    "/groups/{group-id}/team",
    "/teamTemplateDefinition/{teamTemplateDefinition-id}/teamDefinition",
    "/teamwork/teamTemplates/{teamTemplate-id}/definitions/{teamTemplateDefinition-id}/teamDefinition",
  ] : ["/groups/{group-id}/team", "/me/joinedTeams/{team-id}", "/users/{user-id}/joinedTeams/{team-id}"];
  const chats = ["/chats/{chat-id}", "/me/chats/{chat-id}", "/users/{user-id}/chats/{chat-id}"];
  const directTeam = "/teams/{team-id}";
  const op = version + " operation ";
  for (const parent of [...teams, directTeam, ...chats]) {
    const owner = chats.includes(parent) ? "chat" : "team";
    const path = parent + "/permissionGrants";
    for (const method of ["GET", "POST"]) grants.set(op + method + " " + path, owner);
    for (const method of ["GET", ...update]) grants.set(op + method + " " + path + "/{resourceSpecificPermissionGrant-id}", owner);
    grants.set(op + "GET " + path + "/$count", owner);
  }
  for (const team of teams) migrations.set(op + "POST " + team + "/completeMigration", "team");
  const channels = [directTeam + "/primaryChannel", "/teamwork/deletedTeams/{deletedTeam-id}/channels/{channel-id}",
    ...teams.flatMap(team => [team + "/primaryChannel", team + "/channels/{channel-id}"])];
  for (const action of ["/startMigration", "/completeMigration"]) {
    for (const channel of channels) migrations.set(op + "POST " + channel + action, "channel");
    for (const chat of chats.slice(1)) migrations.set(op + "POST " + chat + action, "chat");
  }

  // Place definitions and building geometry are separate from looking up a
  // room, reserving a desk, checking in or setting a personal work location.
  const place = "/places/{place-id}";
  const map = place + "/graph.building/map";
  const building = "/places/{}/microsoft.graph.building";
  const doc = version + " documentation ";
  places.set(op + "POST /places", "place");
  if (version === "beta") places.set(doc + "PATCH /places", "place");
  places.set(doc + "POST " + building + "/ingestMapFile", "building");
  places.set(doc + "DELETE " + building + "/map", "buildingmap");
  for (const method of update) {
    places.set(op + method + " " + place, "place");
    places.set(op + method + " " + map, "buildingmap");
  }
  for (const room of ["room", "workspace"]) {
    const collection = place + "/graph.roomList/" + room + "s";
    places.set(op + "POST " + collection, "roomlist");
    for (const method of update) places.set(op + method + " " + collection + "/{" + room + "-id}", "roomlist");
  }
  for (const part of ["footprint", "level", "fixture", "section", "unit"]) {
    const nested = part !== "level" && part !== "footprint";
    const collection = (nested ? map + "/levels/{levelMap-id}" : map) + "/" + part + "s";
    places.set(op + "POST " + collection, part + "map");
    for (const method of update) {
      places.set(op + method + " " + collection + "/{" + part + "Map-id}", part + "map");
      if (nested) places.set(doc + method + " " + building + "/map/levels/{}/" + part + "s/{}", part + "map");
    }
  }
}
verifyRoutes(grants, "9ad9cd60363fa7750aacb714913e0890967da02bd6fc0ea39500581f55382172");
verifyRoutes(migrations, "6274d71ace190daee40cf911609c76d855c4bfc4b541cb50d59bc9afb29afa9b");
verifyRoutes(places, "a96778d070a511ff478dec0cc6161b327125cb336b520b2f3e8419e12611d37e");

const placeFacts = new Map([
  ["place", "Represents different space types within a tenant."],
  ["roomlist", "Represents a group of rooms created by the company."],
  ["building", "Ingest the map file for a [building]"],
  ["buildingmap", "Represents a map file associated with a building in Places."],
  ["footprintmap", "defines the approximate physical extent of a referenced building."],
  ["levelmap", "defines the physical floor structure within a building."],
  ["fixturemap", "defines movable or semi-permanent physical assets within a space."],
  ["sectionmap", "defines sections (such as zones or partitions) on the floor of a building."],
  ["unitmap", "defines units (such as rooms or offices) on the floor of a building."],
]);

export function administrativeAction(row: Source, input: Evidence, hint: string | undefined) {
  const pages = input.resourcePages;
  if (!pages || !row.path || !row.method) return;
  const key = [row.version, row.kind, row.method, row.path].join(" ");
  const fact = (slug: string, statement: string) => {
    const page = row.version + ":resources/" + slug + ".md";
    assert(pages.get(page)?.includes(statement), "review administration evidence " + page);
    return page;
  };
  const place = places.get(key);
  if (place) {
    const statement = placeFacts.get(place);
    assert(statement);
    return { kind: "excluded" as const, evidence: fact(place, statement),
      reason: "This operation changes organization space definitions or building maps in Microsoft Places." };
  }
  const grant = grants.get(key);
  if (grant) {
    const owner = fact(grant, "A collection of permissions granted to apps");
    const permission = fact("resourcespecificpermissiongrant", "Specifies the permission that a specific Microsoft Entra app has.");
    return { kind: "excluded" as const, evidence: owner + ", " + permission,
      reason: "Resource-specific application grants administer app access to a " + grant + "." };
  }
  const target = migrations.get(key);
  if (!target || row.kind !== "operation" || row.scopes.length || row.documentation.length) return;
  const action = row.path.endsWith("/startMigration") ? "startmigration" : "completemigration";
  const slug = target + "-" + action;
  const api = row.version + ":api/" + slug + ".md";
  if (hint !== api || !input.unsupported?.has(api) || input.pageScopes.get(api)?.length !== 0) return;
  const owner = fact(target, "(../api/" + slug + ".md)");
  return { kind: "excluded" as const, evidence: owner + ", " + api,
    reason: "The " + target + " migration action manages external message imports and explicitly denies work-account delegation." };
}
