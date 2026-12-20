import assert from "node:assert/strict";
import type { Resolution, SiblingProof, Transport } from "./resolution.ts";

const entries = [
  ["names", "Names", "personName"], ["emails", "Emails", "itemEmail"], ["phones", "Phones", "itemPhone"],
  ["positions", "Positions", "workPosition"], ["education", "EducationalActivities", "educationalActivity"],
  ["projects", "Projects", "projectParticipation"], ["certifications", "Certifications", "personCertification"],
  ["awards", "Awards", "personAward"], ["interests", "Interests", "personInterest"],
  ["patents", "Patents", "itemPatent"], ["publications", "Publications", "itemPublication"],
  ["skills", "Skills", "skillProficiency"], ["languages", "Languages", "languageProficiency"],
] as const;
export const profilePairs = new Map<string, typeof entries[number]>(
  entries.map(row => ["beta:me.profile.List" + row[1], row]));
for (const row of entries) {
  if (["skills", "languages", "positions", "education", "projects", "certifications", "awards", "patents", "publications"].includes(row[0])) {
    profilePairs.set("beta:users.profile.List" + row[1], row);
  }
}
const text = { nullable: "string" };
const display = { displayName: text };

// These selectors add one protected handle to a reduced list projection.
// The original list must never issue it, and the detail request consumes
// only that list's handle under the same signed-in account.
export function profilePair(first: Exclude<Resolution, { kind: "excluded" }>, second: SiblingProof,
  registry: ReadonlyMap<string, Transport>) {
  const entry = profilePairs.get(first.sourceId);
  assert(entry);
  const [name, collection, type] = entry;
  if (first.sourceId.startsWith("beta:users.")) {
    const base = "people.colleague." + name;
    const selector = base + ".select";
    const path = "/users/{user-id}/profile/" + (name === "education" ? "educationalActivities" : name);
    assert(first.transportId === base && second.transportId === selector && first.sourceId === second.sourceId &&
      [first, second].every(row => row.kind === "selected" && row.authority === row.transportId &&
        row.target === "users" && row.path === path && row.scope === "User.Read.All" && row.version === "beta" &&
        row.paging === "page" && row.method === "GET" && row.effect === "read" &&
        row.documentation === "profile-list-" + collection.toLowerCase()), "invalid colleague selector pair");
    const original = JSON.parse(first.preconditions);
    assert(original.sharedResource === "people" && !original.produces);
    assert.deepEqual(original.sharedSelect, ["allowedAudiences"]);
    assert.deepEqual(original.consumes, { userId: { kind: "people.member", from: ["people.directory.member"] } });
    assert.deepEqual(JSON.parse(second.preconditions), { ...original, produces: { field: "id", kind: selector },
      ...(name === "skills" && { profileContentType: "application/json" }) });
    const label = name === "positions" ? { detail: { nullable: { jobTitle: text } } } :
      name === "education" ? { institution: { nullable: display } } : display;
    assert.deepEqual(JSON.parse(second.projection), { id: "id", ...label });
    const child = registry.get(base + ".detail");
    assert(child && child.path === path + "/{" + type + "-id}" && child.scope === first.scope && child.paging === "single" &&
      child.operationId === "users.profile.Get" + collection && child.version === "beta", "missing colleague item");
    assert.deepEqual(JSON.parse(child.preconditions).consumes, { ...original.consumes,
      entryId: { kind: selector, from: [selector], parents: ["userId"] } });
    return;
  }
  const base = "people.profile." + name;
  const kind = base + ".select";
  const path = "/me/profile/" + (name === "education" ? "educationalActivities" : name);
  assert(first.transportId === base && second.transportId === kind && first.sourceId === second.sourceId &&
    [first, second].every(t => t.kind === "selected" && t.authority === t.transportId && t.method === "GET" &&
      t.version === "beta" && t.target === "me" && t.path === path && t.scope === "User.Read" &&
      t.documentation === "profile-list-" + collection.toLowerCase() && t.paging === "page" && t.effect === "read"),
  "invalid profile selector pair");
  assert.deepEqual(JSON.parse(first.preconditions), {});
  assert.deepEqual(JSON.parse(second.preconditions), { produces: { field: "id", kind } });
  const label = name === "emails" || name === "phones" ? { type: text } :
    name === "positions" ? { detail: { nullable: { jobTitle: text } } } :
    name === "education" ? { institution: { nullable: display } } : display;
  assert.deepEqual(JSON.parse(second.projection), { id: "id", ...label });
  const id = base + ".visibility";
  const child = registry.get(id);
  const slot = type + "-id";
  assert(child && child.id === id && child.authority === id && child.target === "me" && child.scope === "User.Read" &&
    child.version === "beta" && child.method === "GET" && child.effect === "read" && child.paging === "single" &&
    child.operationId === "me.profile.Get" + collection && child.path === path + "/{" + slot + "}",
  "unverified profile visibility read");
  assert.deepEqual(JSON.parse(child.preconditions), { args: { entryId: "id" }, ids: { [slot]: "entryId" },
    consumes: { entryId: { kind, from: [kind] } } });
  assert.deepEqual(JSON.parse(child.projection), { id: "id", allowedAudiences: text, lastModifiedDateTime: text });
}
