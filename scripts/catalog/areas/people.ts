import assert from "node:assert/strict";
import { changes } from "../../../packages/graph/src/changes/people.ts";
import { colleagueFacets } from "../../../packages/graph/src/people-facets.ts";
import { facetReads, profileSummaries } from "../../../packages/graph/src/reads/people-facets.ts";
import { photoReads } from "../../../packages/graph/src/reads/people-photo.ts";
import { personalPeopleReads } from "../../../packages/graph/src/reads/people-personal.ts";
import { profileReads, profileSelectors, profileVisibility } from "../../../packages/graph/src/reads/people-profile.ts";
import { sharedPeopleReads } from "../../../packages/graph/src/reads/people-shared.ts";
import { contactDetails, reads } from "../../../packages/graph/src/reads/people.ts";
import type { Resolution } from "../resolution.ts";
import type { Area, Evidence, Family, Source } from "../families.ts";

function path(row: Source) {
  return row.path?.replace(/\{[^/{}]*\}/g, "{}").toLowerCase() ?? "";
}

function family(target: string, task: string, effect = "read"): Family {
  return { target, task, effect };
}

function outside(row: Source, decision: Family, evidence: string, reason: string): Family {
  const pages = row.kind === "operation" ? row.documentation : [row.documentation];
  return pages.includes(evidence)
    ? { ...decision, status: "excluded", evidence, reason }
    : { ...decision, status: "review", reason: "Verify the exact route before exclusion. " + reason };
}

function resource(row: Source, target: string, name: string, suffix: string, editable = true) {
  if (row.method === "GET") {
    if (suffix === "") return family(target, "list " + name);
    if (suffix === "/{}") return family(target, "get " + name);
    if (suffix === "/$count") return family(target, "count " + name);
  }
  if (editable) {
    if (row.method === "POST" && suffix === "") return family(target, "create " + name, "create");
    if (row.method === "PATCH" && suffix === "/{}") return family(target, "edit " + name, "update");
    if (row.method === "DELETE" && suffix === "/{}") return family(target, "delete " + name, "delete");
  }
}

function singleton(row: Source, target: string, name: string) {
  if (row.method === "GET") return family(target, "get " + name);
  if (row.method === "PATCH") return family(target, "edit " + name, "update");
  if (row.method === "DELETE") return family(target, "delete " + name, "delete");
}

function photo(row: Source, target: string, tail: string) {
  if (tail === "/photo") return singleton(row, target, "photo metadata");
  if (tail === "/photos" || tail === "/photos/{}") {
    return resource(row, target, "photo sizes", tail.slice("/photos".length), false);
  }
  if (tail === "/photo/$value" || tail === "/photos/{}/$value") {
    const name = tail === "/photo/$value" ? "photo content" : "sized photo content";
    if (row.method === "GET") return family(target, "get " + name);
    if (row.method === "PUT" || row.method === "PATCH") return family(target, "replace " + name, "replace");
    if (row.method === "DELETE") return family(target, "delete " + name, "delete");
  }
}

function mailbox(row: Source, owner: string, tail: string) {
  const match = /^\/contactfolders(\/{}\/childfolders)?(\/{}\/permanentdelete|\/{}|\/\$count|\/delta(?:\(\))?)?$/.exec(tail);
  if (match) {
    const name = match[1] ? "child contact folders" : "contact folders";
    const suffix = match[2] ?? "";
    if (row.method === "GET" && (suffix === "/delta" || suffix === "/delta()")) {
      return family(owner, "track changes to " + name);
    }
    if (row.method === "POST" && suffix === "/{}/permanentdelete") {
      return family(owner, "purge " + name, "permanent delete");
    }
    return resource(row, owner, name, suffix);
  }
  const contact = /^(?:\/contactfolders\/{}(\/childfolders\/{}(\/\.\.\.)?)?)?\/contacts(.*)$/.exec(tail);
  if (!contact) return;
  const container = contact[2] ? "descendant folder" : contact[1] ? "child folder"
    : tail.startsWith("/contactfolders/") ? "selected folder" : "default folder";
  const target = owner + " " + container;
  const suffix = contact[3] ?? "";
  if (row.method === "GET" && (suffix === "/delta" || suffix === "/delta()")) {
    return family(target, "track contact changes");
  }
  if (row.method === "POST" && suffix === "/{}/permanentdelete") {
    return family(target, "purge contact", "permanent delete");
  }
  if (suffix.startsWith("/{}/extensions")) {
    return resource(row, target, "contact extensions", suffix.slice("/{}/extensions".length));
  }
  return resource(row, target, "contacts", suffix) ??
    (suffix.startsWith("/{}/") ? photo(row, target + " contact", suffix.slice(3)) : undefined);
}

function reporting(row: Source, target: string, tail: string) {
  if (row.method === "GET") {
    if (tail === "/manager") return family(target, "get manager");
    if (tail === "/manager/$ref") return family(target, "get manager reference");
    const match = /^\/(directreports|transitivereports)(\/{}|)(?:\/graph\.(user|orgcontact))?(\/\$count)?$/.exec(tail);
    if (match) {
      const name = match[1] === "directreports" ? "direct reports" : "transitive reports";
      return resource(row, match[3] ? target + " " + match[3] : target, name, match[4] ?? match[2] ?? "", false);
    }
  }
  if (tail !== "/manager/$ref" && tail !== "/manager/{}/$ref") return;
  const agent = row.kind === "documentation" && row.documentation.startsWith("agentuser-");
  const subject = agent ? "agent user" : target;
  const reason = "Changing the reporting hierarchy is directory administration.";
  if (row.method === "PUT" || row.method === "POST") {
    return outside(row, family(subject, "assign manager", "assign manager"),
      agent ? "agentuser-post-manager" : "user-post-manager", reason);
  }
  if (row.method === "DELETE") {
    return outside(row, family(subject, "remove manager", "remove manager"),
      agent ? "agentuser-delete-manager" : "user-delete-manager", reason);
  }
}

const directoryQueries = new Map([
  ["/getavailableextensionproperties", "list available extension properties"],
  ["/getbyids", "look up directory objects by ID"],
  ["/getuserownedobjects", "find user-owned directory objects"],
  ["/validateproperties", "validate directory properties"],
  ["/{}/checkmembergroups", "check group memberships"],
  ["/{}/checkmemberobjects", "check directory memberships"],
  ["/{}/getmembergroups", "get group memberships"],
  ["/{}/getmemberobjects", "get directory memberships"],
]);

// Generated directory methods do not all have an operation page. The
// orgContact resource defines the collection and explicitly makes it read-only.
const organizationOnly = new Map([
  ["contacts.GetCount-60f9 GET /contacts/$count", family("organization directory", "count contacts")],
  ["contacts.delta GET /contacts/delta()", family("organization directory", "track contact changes")],
  ["contacts.orgContact.UpdateOrgContact PATCH /contacts/{orgContact-id}", family("organization directory", "edit contacts", "update")],
  ["contacts.orgContact.DeleteOrgContact DELETE /contacts/{orgContact-id}", family("organization directory", "delete contacts", "delete")],
  ["contacts.orgContact.restore POST /contacts/{orgContact-id}/restore", family("organizational contact", "restore contact", "restore")],
]);

const syncMethods = new Set([
  "v1.0:contacts.GetOnPremisesSyncBehavior GET /contacts/{orgContact-id}/onPremisesSyncBehavior",
  "v1.0:contacts.UpdateOnPremisesSyncBehavior PATCH /contacts/{orgContact-id}/onPremisesSyncBehavior",
  "v1.0:contacts.DeleteOnPremisesSyncBehavior DELETE /contacts/{orgContact-id}/onPremisesSyncBehavior",
]);

const directoryActions = new Map<string, { resource: string; slug: string; reason: string }>();
function administrativeAction(version: string, name: string, resource: string, slug: string, reason: string) {
  directoryActions.set(version + ":contacts." + name + " POST /contacts/" + name, { resource, slug, reason });
}
administrativeAction("v1.0", "getAvailableExtensionProperties", "directoryobject", "directoryobject-getavailableextensionproperties",
  "This action inventories the directory’s registered extension definitions.");
administrativeAction("beta", "getUserOwnedObjects", "directory", "directory-deleteditems-getuserownedobjects",
  "This action inventories deleted directory objects owned by a user for directory recovery.");
for (const version of ["v1.0", "beta"]) {
  administrativeAction(version, "validateProperties", "directoryobject", "directoryobject-validateproperties",
    "This action checks tenant naming policy for Microsoft 365 group provisioning.");
}

function directory(row: Source) {
  const target = "organizational contact";
  const match = /^\/contacts(\/.*|)$/.exec(path(row));
  if (!match) return;
  const suffix = match[1] ?? "";
  if (row.kind === "operation" && (row.version === "v1.0" || row.version === "beta")) {
    const key = [row.version + ":" + row.operationId, row.method, row.path].join(" ");
    const action = directoryActions.get(key);
    const query = directoryQueries.get(suffix);
    const sync = syncMethods.has(key) && singleton(row, target, "on-premises sync behavior");
    if (row.id === row.version + ":" + row.operationId && !row.documentation.length && !row.scopes.length) {
      if (row.body && action && query) return {
        ...family("organization directory", query), status: "excluded" as const, reason: action.reason,
        evidence: "https://learn.microsoft.com/en-us/graph/api/resources/" + action.resource + "?view=graph-rest-" + row.version,
      };
      if (sync && row.body === (row.method === "PATCH")) return {
        ...sync, status: "excluded" as const,
        reason: "Directory synchronization settings govern whether an administrator-managed contact is managed on premises or in the cloud.",
        evidence: "https://learn.microsoft.com/en-us/graph/api/resources/orgcontact?view=graph-rest-v1.0",
      };
    }
    const decision = organizationOnly.get([row.operationId, row.method, row.path].join(" "));
    if (decision) return {
      ...decision, status: "excluded" as const,
      evidence: "https://learn.microsoft.com/en-us/graph/api/resources/orgcontact?view=graph-rest-" + row.version,
      reason: row.method === "GET"
        ? "This request counts or tracks the entire organizational contact directory without a selected contact."
        : "Graph defines organizational contacts as administrator-managed and read-only. This method would change a directory record.",
    };
  }
  if (row.method === "GET" && ["", "/delta", "/delta()"].includes(suffix)) {
    return outside(row, family("organization directory", suffix ? "track contact changes" : "list contacts"),
      suffix ? "orgcontact-delta" : "orgcontact-list", "Organization-wide contact inventory is outside user lookups.");
  }
  if (row.method === "POST") {
    const query = directoryQueries.get(suffix);
    if (query) return family(target, query);
    if (suffix === "/{}/restore") return family(target, "restore contact", "restore");
    if (suffix === "/{}/retryserviceprovisioning") {
      return outside(row, family(target, "retry service provisioning", "provision"),
        "orgcontact-retryserviceprovisioning", "Repairing directory provisioning is an administrative operation.");
    }
  }
  if (suffix === "/{}/onpremisessyncbehavior") return singleton(row, target, "on-premises sync behavior");
  const member = /^\/{}\/(memberof|transitivememberof)(\/{}|)(?:\/graph\.(group|administrativeunit))?(\/\$count)?$/.exec(suffix);
  if (member) return resource(row, member[3] ? target + " " + member[3] : target,
    member[1] === "memberof" ? "direct memberships" : "transitive memberships", member[4] ?? member[2] ?? "", false);
  if (suffix.startsWith("/{}/serviceprovisioningerrors")) {
    return resource(row, target, "service provisioning errors", suffix.slice("/{}/serviceprovisioningerrors".length), false);
  }
  return resource(row, "organization directory", "contacts", suffix) ??
    (suffix.startsWith("/{}/") ? reporting(row, target, suffix.slice(3)) : undefined);
}

// User.ReadWrite covers one's own profile. Altering these properties for
// another member manages that person's directory profile under User.ReadWrite.All.
// Keep /me, annotations, mailbox contacts and all targeted GETs separate.
const managedProfile = new Map<string, string>([
  ["users.DeleteProfile DELETE /users/{user-id}/profile", "profile-delete"],
]);
for (const [collection, item, slug] of [
  ["account", "userAccountInformation", "useraccountinformation"],
  ["addresses", "itemAddress", "itemaddress"],
  ["anniversaries", "personAnnualEvent", "personanniversary"],
  ["awards", "personAward", "personaward"],
  ["certifications", "personCertification", "personcertification"],
  ["educationalActivities", "educationalActivity", "educationalactivity"],
  ["emails", "itemEmail", "itememail"],
  ["interests", "personInterest", "personinterest"],
  ["languages", "languageProficiency", "languageproficiency"],
  ["names", "personName", "personname"],
  ["patents", "itemPatent", "itempatent"],
  ["phones", "itemPhone", "itemphone"],
  ["positions", "workPosition", "workposition"],
  ["projects", "projectParticipation", "projectparticipation"],
  ["publications", "itemPublication", "itempublication"],
  ["skills", "skillProficiency", "skillproficiency"],
  ["webAccounts", "webAccount", "webaccount"],
  ["websites", "personWebsite", "personwebsite"],
] as const) {
  const segment = collection.charAt(0).toUpperCase() + collection.slice(1);
  const root = "/users/{user-id}/profile/" + collection;
  const path = root + "/{" + item + "-id}";
  const create = collection === "account" ? "accounts" : collection.toLowerCase();
  managedProfile.set("users.profile.Create" + segment + " POST " + root, "profile-post-" + create);
  managedProfile.set("users.profile.Update" + segment + " PATCH " + path, slug + "-update");
  managedProfile.set("users.profile.Delete" + segment + " DELETE " + path, slug + "-delete");
}

function administered(row: Source, decision: Family | undefined) {
  if (!decision || row.kind !== "operation" || !row.scopes.includes("User.ReadWrite.All")) return decision;
  const key = [row.operationId, row.method, row.path].join(" ");
  const slug = row.version === "beta" ? managedProfile.get(key) : undefined;
  if (slug && row.scopes.includes("User.ReadWrite")) return outside(row, decision, slug,
    "This action manages another member’s profile under User.ReadWrite.All. The signed-in user’s own profile stays separate.");
  if ((row.version === "v1.0" || row.version === "beta") && row.scopes.includes("ProfilePhoto.ReadWrite.All") &&
      (key === "users.UpdatePhotoContent PUT /users/{user-id}/photo/$value" ||
       key === "users.DeletePhotoContent DELETE /users/{user-id}/photo/$value")) {
    return outside(row, decision, row.method === "DELETE" ? "profilephoto-delete" : "profilephoto-update",
      "Changing a different member’s profile photo is an administrator action. This does not cover personal, contact or group photos.");
  }
  return decision;
}

// The generated PATCH accepts a profilePhoto JSON object. Every documented
// property is read-only. Updating the actual image uses binary /$value.
const metadataUpdates = new Set(["groups.UpdatePhoto PATCH /groups/{group-id}/photo"]);
const unsupportedPhotoDeletes = new Set<string>();
for (const [op, owner] of [["users", "/users/{user-id}"], ["me", "/me"]] as const) {
  metadataUpdates.add(op + ".UpdatePhoto PATCH " + owner + "/photo");
  for (const [suffix, folder] of [
    ["", ""],
    [".contactFolders", "/contactFolders/{contactFolder-id}"],
    [".contactFolders.childFolders", "/contactFolders/{contactFolder-id}/childFolders/{contactFolder-id1}"],
  ] as const) {
    metadataUpdates.add(op + suffix + ".contacts.UpdatePhoto PATCH " + owner + folder + "/contacts/{contact-id}/photo");
    unsupportedPhotoDeletes.add(op + suffix + ".contacts.DeletePhotoContent DELETE " + owner + folder + "/contacts/{contact-id}/photo/$value");
  }
}
const managerChanges = new Set(["me.UpdateRefManager PUT /me/manager/$ref", "me.DeleteRefManager DELETE /me/manager/$ref"]);
const settings = new Map<string, string>();
for (const [method, action] of [["GET", "Get"], ["PATCH", "Update"], ["DELETE", "Delete"]] as const) {
  settings.set("copilot.settings." + action + "People " + method + " /copilot/settings/people", "copilotPeopleAdminSetting");
  settings.set("copilot.settings.people." + action + "EnhancedPersonalization " + method +
    " /copilot/settings/people/enhancedPersonalization", "enhancedPersonalizationSetting");
}

function resourceExclusion(row: Source, decision: Family | undefined): Family | undefined {
  if (!decision || row.kind !== "operation" || row.documentation.length || row.scopes.length ||
      (row.version !== "v1.0" && row.version !== "beta")) return decision;
  const key = [row.operationId, row.method, row.path].join(" ");
  function excluded(resource: string, reason: string): Family {
    assert(decision);
    return { ...decision, status: "excluded", reason,
      evidence: "https://learn.microsoft.com/en-us/graph/api/resources/" + resource + "?view=graph-rest-" + row.version };
  }
  if (row.body && row.id === row.version + ":" + row.operationId && metadataUpdates.has(key)) return excluded("profilephoto",
    "The JSON photo object contains only read-only metadata. Updating a photo requires binary content at the separate /$value endpoint.");
  if (unsupportedPhotoDeletes.has(key)) return excluded("profilephoto",
    "Graph explicitly rules out deleting an Outlook contact photo, including in a selected folder.");
  if (managerChanges.has(key)) return excluded("user",
    "Assigning or removing the signed-in user’s manager changes the directory reporting hierarchy.");
  if (row.version === "beta" && settings.has(key)) return excluded("enhancedpersonalizationsetting",
    "This Copilot administrator setting controls personalization across the organization and its group exceptions.");
  return decision;
}

export function assertEvidence(input: Evidence) {
  for (const slug of ["skillproficiency", "languageproficiency", "workposition", "projectparticipation",
    "personcertification", "educationalactivity", "itempublication", "personaward", "itempatent"]) {
    const resource = input.resourcePages?.get("beta:resources/" + slug + ".md");
    assert(resource && /^\|allowedAudiences\|String\|.*`organization`.*`everyone`/m.test(resource),
      "review colleague profile audience " + slug);
  }
  for (const version of ["v1.0", "beta"]) {
    const page = input.resourcePages?.get(version + ":resources/orgcontact.md");
    assert(page?.includes("Organizational contacts are managed by an organization's administrators") &&
      page.includes("read-only in Microsoft Graph") && page.includes("../api/orgcontact-list.md") &&
      page.includes("../api/orgcontact-delta.md"), "review organizational contact ownership and inventory methods");
  }
  const controls = new Set<string>();
  const inventory = new Set<string>();
  const actions = new Set<string>();
  const resources = new Set<string>();
  for (const row of input.sources) {
    if (row.topic !== "People" || row.kind !== "operation") continue;
    const key = [row.operationId, row.method, row.path].join(" ");
    const control = row.version + ":" + key;
    const action = directoryActions.get(control);
    if (action || syncMethods.has(control)) {
      assert(directory(row)?.status === "excluded", "review directory operation " + row.id);
      if (action) {
        const resource = input.resourcePages?.get(row.version + ":resources/" + action.resource + ".md");
        const api = row.version + ":api/" + action.slug + ".md";
        const root = action.resource === "directory" ? "/directory/deletedItems" : "/directoryObjects";
        const url = "https://learn.microsoft.com/graph/api/" + action.slug + "?view=graph-rest-" + row.version.replace(/^v/, "");
        assert(input.operationEvidence?.get(row.id)?.url === url && resource?.includes("../api/" + action.slug + ".md") &&
          input.apiRequests?.get(api)?.has("POST " + root + row.path.slice("/contacts".length)),
        "review directory action " + row.id);
      } else {
        const shape = input.models?.get(row.id);
        assert(shape?.target === "microsoft.graph.onPremisesSyncBehavior" &&
          (row.method !== "PATCH" || shape.request === shape.target) &&
          input.resourcePages?.get("v1.0:resources/orgcontact.md")?.includes("synced from an on-premises directory"),
        "review organization contact sync control " + row.id);
      }
      controls.add(row.id);
    }
    if (organizationOnly.has(key)) {
      assert(!row.documentation.length && !row.scopes.length, "review new directory evidence " + row.id);
      inventory.add(row.id);
    }
    const special = resourceExclusion(row, family("selected user", "profile"));
    if (special?.status === "excluded") {
      const page = (name: string) => input.resourcePages?.get(row.version + ":resources/" + name + ".md");
      const model = settings.get(key);
      if (model) {
        const policy = page("enhancedpersonalizationsetting");
        assert(input.models?.get(row.id)?.target === "microsoft.graph." + model &&
          policy?.includes("|isEnabledInOrganization|Boolean|") && policy.includes("|disabledForGroup|String|"),
        "review Copilot setting ownership " + row.id);
      } else if (metadataUpdates.has(key)) {
        const shape = input.models?.get(row.id);
        const requests = input.apiRequests?.get(row.version + ":api/profilephoto-update.md");
        const properties = page("profilephoto")?.split("## Properties")[1]?.split("## Relationships")[0];
        assert(row.body && shape?.request === "microsoft.graph.profilePhoto" && shape.response === shape.request &&
          properties?.includes("|id|string|Read-only.|") && properties.includes("|height|int32|The height of the photo. Read-only.|") &&
          properties.includes("|width|int32|The width of the photo. Read-only.|") &&
          properties.split("\n").filter(line => line.startsWith("|")).length === 5 &&
          requests?.has("PUT /me/photo/$value") && requests.has("PUT /groups/{}/photo/$value") &&
          requests.has("PATCH /me/contacts/{}/photo/$value") && ![...requests].some(r => /PATCH .*\/photo$/.test(r)),
        "review JSON photo metadata " + row.id);
      } else if (managerChanges.has(key)) {
        const slug = row.method === "DELETE" ? "user-delete-manager" : "user-post-manager";
        assert(page("user")?.includes("../api/" + slug + ".md"), "review directory manager changes");
      } else {
        assert(page("profilephoto")?.includes("The delete operation supports only user or group photos, but _not Outlook contact nor Teams photos_"),
          "review deleted photo target " + row.id);
      }
      resources.add(row.id);
    }
    const decision = administered(row, family("selected user", "profile"));
    if (decision?.status !== "excluded") continue;
    const page = row.version + ":api/" + decision.evidence + ".md";
    const requests = input.apiRequests?.get(page);
    const request = row.method + " " + row.path.replace(/\{[^/{}]+\}/g, "{}");
    assert(requests?.has(request) && requests.has(request.replace("/users/{}", "/me")) &&
      input.pageScopes.get(page)?.includes("User.ReadWrite.All"), "review selected member administration " + row.id);
    actions.add(row.id);
  }
  assert.equal(inventory.size, 2 * organizationOnly.size, "changed organization contact inventory");
  assert.equal(controls.size, directoryActions.size + syncMethods.size, "changed directory administration methods");
  assert.equal(resources.size, 2 * (metadataUpdates.size + unsupportedPhotoDeletes.size + managerChanges.size) + settings.size, "changed People resource methods");
  assert.equal(actions.size, managedProfile.size + 4, "changed selected member profile actions");
  const beta = (resource: string) => input.resourcePages?.get("beta:resources/" + resource + ".md");
  const flag = beta("followupflag");
  const time = beta("datetimetimezone");
  const person = beta("person");
  assert(beta("contact")?.includes("|flag|[followupFlag](followupflag.md)") &&
    flag?.includes("|flagStatus|String|") && flag.includes("|dueDateTime|**dateTimeTimeZone**|") &&
    time?.includes("|dateTime|String|") && time.includes("|timeZone|String|"), "review contact follow-up fields");
  assert(person?.includes("|isFavorite|Boolean|") && person.includes("|mailboxType|String|"), "review People suggestion fields");
  for (const version of ["v1.0", "beta"]) {
    const properties = {
      contactfolder: ["id|String", "displayName|String", "parentFolderId|String"],
      contact: ["id|String", "displayName|String", "parentFolderId|String", "companyName|String", "department|String",
        "jobTitle|String", "categories|String collection", "lastModifiedDateTime|DateTimeOffset"],
      distributionlist: ["displayName|String", "id|String", "lastModifiedDateTime|DateTimeOffset", "categories|String collection"],
      profilephoto: ["width|int32", "height|int32"],
      person: ["displayName|String", "companyName|String"],
    };
    for (const [name, fields] of Object.entries(properties)) {
      const page = input.resourcePages?.get(version + ":resources/" + name + ".md");
      for (const field of fields) assert(page?.includes("|" + field + "|"), "review " + version + " " + name + " " + field);
    }
    for (const { transport: t } of [...personalPeopleReads, ...photoReads]) {
      const page = version + ":api/" + t.documentation + ".md";
      const request = "GET " + t.path.replace(/\{[\w-]+\}/g, "{}");
      const child = t.operationId.startsWith("me.contactFolders.childFolders.");
      const shape = child ? request.replace("/childFolders/{}/contacts", "/childFolders/{}/.../contacts") : request;
      assert(input.apiRequests?.get(page)?.has(shape) && input.pageScopes.get(page)?.includes(t.scope) &&
        (!child || input.pageScopes.get(page + "#" + version + ":" + t.operationId)?.includes(t.scope)),
        "review personal People route and permission " + page + " " + request);
    }
  }
  const summary = beta("profile");
  assert(summary?.includes("[personName](personname.md) collection") &&
    summary.includes("[skillProficiency](skillproficiency.md) collection"), "review profile summary relationships");
  for (const { transport } of profileSummaries) {
    const page = "beta:api/profile-get.md";
    assert(input.apiRequests?.get(page)?.has("GET " + transport.path.replace("{user-id}", "{}")) &&
      input.pageScopes.get(page)?.includes(transport.scope), "review profile summary source");
  }
  for (const { list, item, entity } of colleagueFacets()) {
    const type = entity.toLowerCase();
    const resource = beta(type);
    assert(resource?.includes("itemfacet.md"), "review colleague facet inheritance " + type);
    for (const route of [list, item]) {
      const page = "beta:api/" + route.documentation + ".md";
      const request = "GET " + route.path.replace(/\{[\w-]+\}/g, "{}");
      assert(input.apiRequests?.get(page)?.has(request) && input.pageScopes.get(page)?.includes(route.scope),
        "review colleague profile route and scope " + page + " " + request);
      for (const key of Object.keys(route.fields)) {
        if (key === "id" || key === "lastModifiedDateTime") continue;
        assert(resource?.split("\n").some(line => line.startsWith("|") && line.split("|")[1]?.trim() === key),
          "review colleague field " + type + "." + key);
      }
    }
  }
  assert(beta("physicaladdress")?.includes("`business`") && beta("physicaladdress")?.includes("|countryOrRegion|String|") &&
    beta("itemphone")?.includes("`businessFax`") && beta("itememail")?.includes("`work`") &&
    beta("localeinfo")?.includes("|locale|string|") && beta("serviceinformation")?.includes("|name "),
  "review colleague work channels");
  for (const key of ["startMonthYear", "endMonthYear", "jobTitle"]) {
    assert(beta("positiondetail")?.includes("|" + key + "|"), "review colleague work dates");
  }
  for (const slug of ["personinterest", "skillproficiency", "projectparticipation"]) {
    assert(beta(slug)?.includes("`askMeAbout`, `ableToMentor`, `wantsToLearn`, `wantsToImprove`"), "review collaboration tags " + slug);
  }
  const facet = beta("itemfacet");
  assert(facet?.includes("`organization`") && facet.includes("`everyone`") && facet.includes("|allowedAudiences|allowedAudiences|") && facet.includes("|lastModifiedDateTime|DateTimeOffset|"),
    "review profile visibility metadata");
  for (const { transport } of [...profileReads, ...profileVisibility]) {
    if (!transport.id.endsWith(".visibility")) continue;
    const resource = transport.documentation.replace(/-get$/, "");
    assert(beta(resource)?.includes("itemfacet.md"), "review profile facet inheritance " + resource);
  }
}

function person(row: Source) {
  const match = /^\/(me|users\/{})(\/.*)$/.exec(path(row));
  if (!match) return;
  const self = match[1] === "me";
  const target = self ? "signed-in user" : "selected user";
  const owner = self ? "own mailbox" : "selected user's mailbox";
  const tail = match[2] ?? "";
  if (tail === "/profile") return administered(row, singleton(row, target, "profile"));
  const detail = /^\/profile\/(account|addresses|anniversaries|awards|certifications|educationalactivities|emails|interests|languages|names|notes|patents|phones|positions|projects|publications|skills|webaccounts|websites)(\/.*|)$/.exec(tail);
  if (detail) return administered(row, resource(row, target, "profile " + detail[1], detail[2] ?? ""));
  if (tail.startsWith("/people")) return resource(row, target, "relevant people", tail.slice("/people".length), false);
  if (tail.startsWith("/distributionlists")) {
    const suffix = tail.slice("/distributionlists".length);
    if (row.method === "POST") {
      if (suffix === "/{}/addmembers") return family(owner, "add distribution list members", "add members");
      if (suffix === "/{}/deletemembers") return family(owner, "remove distribution list members", "remove members");
    }
    if (suffix.startsWith("/{}/members")) {
      if (row.method === "GET" && suffix === "/{}/members/{}/contact") return family(owner, "get list member contact");
      return resource(row, owner, "distribution list members", suffix.slice("/{}/members".length), false);
    }
    return resource(row, owner, "distribution lists", suffix);
  }
  if (tail === "/joinedgroups/{}/photos") return photo(row, target + " joined group", "/photos");
  const contacts = mailbox(row, owner, tail);
  if (!self && contacts && row.method === "GET" && row.version === "v1.0") {
    // outlook-get-shared-contacts-folders documents three reads with a known folder ID.
    // A directory match cannot establish which folder was shared with this user.
    if (tail === "/contactfolders") return {
      ...contacts, reason: "No verified shared-folder discovery route or owner-bound folder reference.",
    };
    if (["/contactfolders/{}", "/contactfolders/{}/contacts", "/contactfolders/{}/contacts/{}"].includes(tail)) {
      return {
        ...contacts,
        reason: "Shared or delegated access needs Contacts.Read.Shared, a verified owner and a folder reference bound to that owner.",
      };
    }
  }
  return resourceExclusion(row, contacts ?? reporting(row, target, tail) ?? administered(row, photo(row, target, tail)));
}

export const area: Area = {
  topic: "People",
  rules: [
    { id: "personal-and-selected-user", classify: person },
    { id: "organization-contacts", classify: directory },
    { id: "group-photo", classify(row) {
      const tail = /^\/groups\/{}(\/photos?.*)$/.exec(path(row))?.[1];
      if (tail) return resourceExclusion(row, photo(row, "selected group", tail));
    } },
    { id: "people-settings", classify(row) {
      const route = path(row);
      if (route === "/copilot/settings/people") return resourceExclusion(row, singleton(row, "tenant", "people settings"));
      if (route === "/copilot/settings/people/enhancedpersonalization") {
        const decision = resourceExclusion(row, singleton(row, "tenant", "enhanced personalization settings"));
        if (decision?.status === "excluded") return decision;
        if (decision) return outside(row, decision,
          row.method === "GET" ? "enhancedpersonalizationsetting-get" : "enhancedpersonalizationsetting-update",
          "Organization personalization policy is tenant administration.");
      }
    } },
  ],
};

const selections = new Map([...reads, ...profileSummaries, ...facetReads, ...photoReads, ...personalPeopleReads, ...contactDetails, ...sharedPeopleReads, ...profileReads, ...profileVisibility].map(({ transport }) => [
  transport.operationId.includes(":") ? transport.operationId : transport.version + ":" + transport.operationId,
  transport,
]));

function primary(sourceId: string, reason: string): Resolution {
  const route = selections.get(sourceId);
  assert(route, "missing People selection " + sourceId);
  const proof = { ...route, sourceId, reason, transportId: route.id };
  return /:(?:api|concepts)\//.test(sourceId)
    ? { ...proof, kind: "omission", path: route.path.replace(/\{[\w-]+\}/g, "{}") }
    : { ...proof, kind: "selected" };
}

function withSelector(sourceId: string, reason: string): Resolution {
  const list = primary(sourceId, reason);
  assert(list.kind === "selected");
  const selector = profileSelectors.find(entry => entry.right.id === list.transportId + ".select")?.transport;
  assert(selector && selector.path === list.path && selector.version + ":" + selector.operationId === sourceId);
  return { ...list, siblings: [{
    ...selector, sourceId, kind: "selected", transportId: selector.id,
    reason: "Use a separate choice for the entry label and its protected reference. The ordinary list grants no selection authority.",
  }] };
}

function alternate(sourceId: string, reason: string): Resolution {
  const route = selections.get(sourceId.replace(/^beta:/, "v1.0:"));
  assert(route && route.version === "v1.0", "missing stable People selection " + sourceId);
  const path = sourceId.includes(":api/") ? route.path.replace(/\{[\w-]+\}/g, "{}") : route.path;
  return { ...route, version: "beta", sourceId, kind: "alternate", path, reason, transportId: route.id };
}

function change(sourceId: string, op: string, familyEffect: string, reason: string): Resolution {
  const action = changes.find(entry => entry.operation.op === op);
  assert(action && sourceId === action.transport.version + ":" + action.transport.operationId);
  const preflights = action.preflights.map(({ id, ...read }) => ({
    ...read, transportId: id, sourceId: read.version + ":" + read.operationId,
    reason: read.operationId === "me.GetContactFolders"
      ? "Recheck the exact custom folder ID, name and non-default marker."
      : "Recheck the contact ID, current name and version before changing the personal record.",
  }));
  return { ...action.transport, transportId: op, kind: "selected", preflights, sourceId, familyEffect, reason };
}

const delegated = "v1.0:concepts/outlook-get-shared-contacts-folders.md#GET /users/{}/contactFolders/{}";

function colleagueResolutions(): Resolution[] {
  return facetReads.map(({ transport: t, right }) => {
    const sourceId = "beta:" + t.operationId;
    const member = "A full profile grant is required for the selected member’s audience metadata. ";
    const original = sharedPeopleReads.find(entry => entry.transport.operationId === t.operationId);
    if (!original) return primary(sourceId, member + right.description);
    const list = primary(sourceId, member + original.right.description);
    assert(list.kind === "selected" && list.transportId === original.operation.op && t.id === list.transportId + ".select");
    return { ...list, siblings: [{ ...t, sourceId, kind: "selected", transportId: t.id, reason: right.description }] };
  });
}

function personalResolutions(): Resolution[] {
  return personalPeopleReads.flatMap(({ transport: t, right }) => {
    const id = t.operationId.includes(":") ? t.operationId : t.version + ":" + t.operationId;
    const owner = t.target === "users" ? "The authenticated user alone fills the user slot. " : "";
    const stable = primary(id, owner + right.description);
    // The preview /me folder routes separately identify a custom folder.
    if (id === "v1.0:me.ListContactFolders" || id === "v1.0:me.GetContactFolders") return [stable];
    const other = alternate(id.replace(/^v1\.0:/, "beta:"), owner +
      "Both versions document the same GET and fields. Keep the stable " + t.scope +
      " selection, its protected inputs and its " + (t.paging === "single" ? "single result." : "bounded paging."));
    return [stable, other];
  });
}

export const resolutions: readonly Resolution[] = [
  ...personalResolutions(),
  ...colleagueResolutions(),
  ...profileSummaries.map(({ transport: t, right }) => primary("beta:" + t.operationId, right.description)),
  ...photoReads.flatMap(({ transport: t, right }) => {
    const id = t.operationId.includes(":") ? t.operationId : t.version + ":" + t.operationId;
    const owner = t.target === "me" ? "User.Read applies to the signed-in user. " :
      t.id.startsWith("people.groups.") ? "Require direct membership and ProfilePhoto.Read.All. " :
      "Require an active member and ProfilePhoto.Read.All. ";
    return [
      primary(id, owner + right.description),
      alternate(id.replace(/^v1\.0:/, "beta:"), owner + "Retain the stable request, rendition constraints and exact " +
        (t.paging === "page" ? "paged width and height projection." : t.path.endsWith("$value") ? "bounded JPEG." : "width and height.")),
    ];
  }),
  primary("beta:me.GetContacts", "Read only the preview follow-up flag and due date for the protected default-folder contact."),
  primary("beta:api/contact-get.md#GET /me/contactfolders/{}/contacts/{}",
    "Use the documented contactfolders spelling and verify the parent for a selected custom-folder contact’s follow-up."),
  primary("beta:me.ListPeople", "The preview collection projects mailbox type alongside display name and favorite status."),

  primary(delegated, "Verify a single known folder under an active member with Contacts.Read.Shared. Release only a protected reference."),
  primary(delegated + "/contacts", "Recheck the member and delegated folder, then verify parentFolderId on every shared contact."),
  primary(delegated + "/contacts/{}", "Bind the selected shared contact to the same member and folder, checking both before and after."),
  primary("v1.0:users.GetManager", "Read one selected member’s immediate manager name and mail with User.Read.All."),
  primary("v1.0:users.ListDirectReports", "Use User.Read and User.ReadBasic.All for the selected member’s immediate reports only."),
  primary("v1.0:users.GetPhoto", "ProfilePhoto.Read.All applies to the selected member’s photo dimensions, without any image content."),
  alternate("beta:users.GetManager", "Same member reference, rechecks, User.Read.All and single manager name and mail."),
  alternate("beta:users.ListDirectReports", "Same member, User.Read with User.ReadBasic.All and bounded direct report names and mail."),
  alternate("beta:users.GetPhoto", "Same member, ProfilePhoto.Read.All and single profile image dimensions."),
  change("v1.0:me.CreateContactFolders", "people.contacts.createFolder", "create",
    "Create only a named personal contact folder. The request cannot grant access."),
  change("v1.0:me.CreateContacts", "people.contacts.create", "create",
    "Add given name and surname in the signed-in user’s default folder without recipients or invitations."),
  change("beta:me.contactFolders.CreateChildFolders", "people.contacts.createChildFolder", "create",
    "Use the preview parent marker and check the returned parent ID before confirming creation."),
  change("beta:me.contactFolders.CreateContacts", "people.contacts.createInFolder", "create",
    "Save the approved name only under a verified custom folder and check the returned parent ID."),
  change("beta:me.UpdateContactFolders", "people.contacts.renameFolder", "update",
    "Recheck the custom marker and current name. A simultaneous rename can still be lost."),
  change("v1.0:me.UpdateContacts", "people.contacts.update", "update",
    "Replace only displayName after a fresh review. This route has no documented atomic rename guard."),
  change("v1.0:me.DeleteContacts", "people.contacts.delete", "delete",
    "Require the exact listed contact and the provider version for If-Match. Never retry a failed deletion."),
  primary("v1.0:me.ListContacts", "List names and companies in the default folder and issue contact references."),
  primary("v1.0:me.GetContacts", "Use a default-folder reference and the stable contact business and mobile phone fields."),
  primary("v1.0:me.contacts.GetPhoto", "Use the contact-specific Contacts.Read row for dimensions only."),
  primary("beta:me.ListContactFolders", "Only the preview resource identifies the default folder. Issue custom folder references only for explicit null wellKnownName."),
  primary("beta:me.GetContactFolders", "Recheck the custom folder marker independently of the localized display name."),
  primary("v1.0:me.contactFolders.ListChildFolders", "Verify each immediate child’s parent before returning its name."),
  primary("v1.0:me.contactFolders.ListContacts", "Check each parent folder and bind issued contacts to that folder."),
  primary("v1.0:api/contact-get.md#GET /me/contactfolders/{}/contacts/{}",
    "Use the documented lowercase folder route with both references and parent check for the stable phone fields."),
  primary("v1.0:api/profilephoto-get.md#GET /me/contactfolders/{}/contacts/{}/photo",
    "Use the documented folder and contact pair with Contacts.Read for dimensions only."),
  primary("v1.0:me.ListDistributionLists", "List personal Outlook distribution lists without members."),
  primary("v1.0:me.GetDistributionLists", "Check a listed personal distribution list and its modification time."),
  primary("v1.0:me.ListPeople", "People.Read returns relevant people with job titles and scored email addresses on this version."),
  primary("v1.0:me.GetManager", "Use User.Read.All for the current user’s immediate manager without expansion."),
  primary("v1.0:me.ListDirectReports", "Pair User.ReadBasic.All with mandatory User.Read. Select names and mail without undocumented top."),
  primary("v1.0:me.GetPhotoContent", "Use the signed-in profile route and User.Read for bounded JPEG content."),
  primary("v1.0:me.contacts.GetPhotoContent", "Use Contacts.Read and a default-folder reference for bounded JPEG content."),
  primary("v1.0:api/profilephoto-get.md#GET /me/contactfolders/{}/contacts/{}/photo/$value",
    "Use the documented lowercase route and Contacts.Read for a JPEG bound to the original custom folder and contact."),
  primary("v1.0:me.GetPhoto", "Use the signed-in user’s existing User.Read scope for profile photo dimensions."),
  primary("v1.0:me.ListPhotos", "List sizes on the signed-in user’s profile with User.Read."),
  primary("beta:me.profile.ListAccount", "Only region, account category and a protected account-entry reference are needed."),
  primary("beta:me.profile.GetAccount", "Read the selected account entry’s audience and modification time without sign-in identifiers."),
  primary("beta:me.profile.ListAddresses", "List address labels and general locations. Exclude street, postal code and mailbox details."),
  primary("beta:me.profile.GetAddresses", "Use the selected address reference for its audience and modification time only."),
  primary("beta:me.profile.ListAnniversaries", "Read the signed-in user’s anniversary dates and types without who created them."),
  primary("beta:me.profile.GetAnniversaries", "Read the audience and modification time of the selected anniversary."),
  primary("beta:me.profile.ListNotes", "Keep the selected user’s own profile note titles separate from messages and note bodies."),
  primary("beta:me.profile.GetNotes", "Read profile note visibility and modification time without opening the note body."),
  primary("beta:me.profile.ListWebAccounts", "Use web service names without web IDs, links, status messages or descriptions."),
  primary("beta:me.profile.GetWebAccounts", "Read visibility and modification time for the selected web account entry."),
  primary("beta:me.profile.ListWebsites", "Use website names without descriptions, linked destinations or creator details."),
  primary("beta:me.profile.GetWebsites", "Check the selected website entry’s audience and modification time."),
  primary("beta:me.profile.GetNames", "Use the selected profile name to read its audience and modification time."),
  primary("beta:me.profile.GetEmails", "Require the separate email-type selection without returning an email address."),
  primary("beta:me.profile.GetPhones", "Require the separate phone-type selection without returning a number."),
  primary("beta:me.profile.GetPositions", "Read visibility and modification time for the selected work position."),
  primary("beta:me.profile.GetEducationalActivities", "Check the selected education entry without grades or school records."),
  primary("beta:me.profile.GetProjects", "Read the selected project entry’s audience and modification time only."),
  primary("beta:me.profile.GetCertifications", "Check one selected certification entry without revealing a credential identifier."),
  primary("beta:me.profile.GetAwards", "Read the audience and modification time for the selected award."),
  primary("beta:me.profile.GetInterests", "Read the audience and modification time for the selected interest."),
  primary("beta:me.profile.GetPatents", "Check the selected patent entry without descriptions or filing details."),
  primary("beta:me.profile.GetPublications", "Check the selected publication entry without links or author information."),
  primary("beta:me.profile.GetSkills", "Read one selected skill entry’s audience and modification time only."),
  primary("beta:me.profile.GetLanguages", "Read the audience and modification time of the selected language entry."),
  withSelector("beta:me.profile.ListNames", "Profile-specific display names and language tags omit other name forms and attribution."),
  withSelector("beta:me.profile.ListEmails", "Read typed email addresses on the personal profile without account identifiers."),
  withSelector("beta:me.profile.ListPhones", "Read personal profile numbers and types independently of Outlook contacts."),
  withSelector("beta:me.profile.ListPositions", "Restrict job history to current status, title and employer without managers or IDs."),
  withSelector("beta:me.profile.ListEducationalActivities", "Read only school and program names, excluding grades and notes."),
  withSelector("beta:me.profile.ListProjects", "Limit profile project entries to names without participants, clients or links."),
  withSelector("beta:me.profile.ListCertifications", "Return certificate names, dates and issuers without credential IDs."),
  withSelector("beta:me.profile.ListAwards", "Use the profile awards collection without descriptions or linked media."),
  withSelector("beta:me.profile.ListInterests", "Use profile interest names without links or inference data."),
  withSelector("beta:me.profile.ListPatents", "Check titles, pending status and issue dates without unpublished descriptions."),
  withSelector("beta:me.profile.ListPublications", "List bibliographic details without description or linked content."),
  withSelector("beta:me.profile.ListSkills", "The skills collection is only documented on the preview work profile."),
  withSelector("beta:me.profile.ListLanguages", "The languages collection is only documented on the preview work profile."),
  alternate("beta:me.ListContacts", "Same default folder, Contacts.Read, paged names, companies and bound references."),
  alternate("beta:me.contacts.GetPhoto", "Same default contact reference and single dimensions response with Contacts.Read."),
  alternate("beta:me.contactFolders.ListChildFolders", "Same folder reference and parent-checked names with Contacts.Read paging."),
  alternate("beta:me.contactFolders.ListContacts", "Same parent check, Contacts.Read, paged contact names, companies and references."),
  alternate("beta:api/profilephoto-get.md#GET /me/contactfolders/{}/contacts/{}/photo",
    "Same documented contact and folder pair, Contacts.Read and single dimensions response."),
  alternate("beta:me.ListDistributionLists", "Same personal lists, Contacts.Read and paged names and references."),
  alternate("beta:me.GetDistributionLists", "Same personal list reference, Contacts.Read and single name and modification time."),
  alternate("beta:me.GetManager", "Same immediate manager, User.Read.All, single name and mail projection."),
  alternate("beta:me.ListDirectReports", "Same signed-in reports, User.Read plus User.ReadBasic.All and bounded name and mail page."),
  alternate("beta:me.GetPhoto", "Same signed-in profile, User.Read and single dimensions response."),
  alternate("beta:me.ListPhotos", "Same signed-in profile, User.Read and paged photo dimensions."),
];
