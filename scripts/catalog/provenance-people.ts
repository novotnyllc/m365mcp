import assert from "node:assert/strict";
import type { Evidence } from "./families.ts";

function photoTable(page: string, kind: string) {
  const parts = page.split("### To retrieve the profile photo of a " + kind + "\n");
  assert.equal(parts.length, 2, "review photo target " + kind);
  const rows = parts[1]!.split("\n##")[0]!.split("\n")
    .filter(line => line.startsWith("|Delegated (work or school account)"));
  assert.equal(rows.length, 1);
  return rows[0]!.split("|").map(cell => cell.trim());
}

export function assertPeoplePages(version: string, page: (slug: string) => string) {
  const photos = page("profilephoto-get");
  assert.equal(photoTable(photos, "contact")[2], "Contacts.Read");
  const routes = new Set(photos.split("\n"));
  for (const root of ["/me", "/users/{id | userPrincipalName}"]) {
    const photo = "GET " + root + "/contactfolders/{contactFolderId}/contacts/{id}/photo";
    assert(routes.has(photo) && routes.has(photo + "/$value"), "review selected contact photo " + version);
  }
  assert(photos.includes("binary data of the requested photo") && photos.includes("../resources/profilephoto.md") &&
    page("profilephoto-update").includes("In the request body, include the binary data of the photo."),
  "review photo content and metadata " + version);
  assert.equal(photoTable(photos, "group")[2], "ProfilePhoto.Read.All");
  const user = photoTable(photos, "user");
  assert(user[2] === "ProfilePhoto.Read.All" && user[3]?.split(", ").includes("User.Read"));
  assert(photos.includes("48x48, 64x64, 96x96, 120x120, 240x240, 360x360, 432x432, 504x504, and 648x648.") &&
    photos.includes("If the size you request is unavailable, you can still get a smaller size"), "review photo rendition bounds");
  for (const [slug, suffix] of [["contact-delta", "/{id}/contacts"], ["contactfolder-delta", ""]]) {
    assert(slug);
    const body = page(slug);
    assert(body.includes("use a `$select` query parameter") && body.includes("odata.maxpagesize={x}") &&
      body.includes("https://graph.microsoft.com/" + version + "/me/contactfolders" + suffix + "/delta?$skiptoken=") &&
      body.includes("`@odata.deltaLink`") && body.includes("`$deltatoken`"), "review continuation " + slug);
  }
  if (version === "beta") {
    for (const slug of ["profile-get", "profile-list-accounts", "profile-list-names", "profile-list-skills", "personname-get", "skillproficiency-get"]) {
      assert(/\|\s*Content-Type\s*\|\s*application\/json\. Required\./.test(page(slug)), "review profile request header " + slug);
    }
    const profile = page("profile-get");
    assert(profile.includes("GET /me/profile\nGET /users/{id | userPrincipalName}/profile") &&
      profile.includes("using the $expand and $select query parameters to retrieve partial information from a user's profile") &&
      profile.includes("GET https://graph.microsoft.com/beta/me/profile?$expand=names($select=first,last),skills($select=displayName)"),
    "review profile relationships and nested selections");
  }
}

// Graph documents a one-level example beside a deeper, variable-length
// navigation. Only the exact generated one-child operations are covered here.
// The ellipsis templates remain separate and confer no recursive navigation.
export function oneChildEvidence(version: string, page: (slug: string) => string, evidence: Evidence) {
  assert(version === "v1.0" || version === "beta");
  const level = "example below shows one level of nesting, but a contact can be located in a child of a child and so on.";
  assert(page("contact-get").includes(level), "review contact nesting depth");
  return [false, true].map(single => {
    const slug = single ? "contact-get" : "user-list-contacts";
    const suffix = single ? "/{id}" : "";
    const nested = "/contactFolders/{id}/childFolders/{id}";
    const pair = "GET /me" + nested + "/.../contacts" + suffix + "\n" +
      "GET /users/{id | userPrincipalName}" + nested + "/contacts" + suffix;
    assert.equal(page(slug).split(pair).length, 2, "review exact child example " + slug);
    const key = ".contactFolders.childFolders." + (single ? "GetContacts" : "ListContacts");
    const tail = "/contactFolders/{contactFolder-id}/childFolders/{contactFolder-id1}/contacts" + (single ? "/{contact-id}" : "");
    const find = (target: "me" | "users") => {
      const id = version + ":" + target + key;
      const row = evidence.sources.find(entry => entry.id === id);
      assert(row?.kind === "operation" && row.topic === "People" && row.version === version && row.operationId === target + key &&
        row.path === (target === "me" ? "/me" : "/users/{user-id}") + tail &&
        row.selector === target && row.method === "GET" && !row.body && !row.unusual, "review child route " + id);
      const model = evidence.models?.get(id);
      assert((single ? model?.response : model?.collection) === "microsoft.graph.contact", "review child response " + id);
      return row;
    };
    const own = find("me");
    const user = find("users");
    const sourcePage = version + ":api/" + slug + ".md";
    const scope = "Contacts.Read";
    assert(!own.documentation.length && !own.scopes.length && user.documentation.includes(slug) &&
      user.scopes.includes(scope) && evidence.pageScopes.get(sourcePage)?.includes(scope) &&
      own.parameters.includes("$select") && (single || own.parameters.includes("#/components/parameters/top")),
    "review child projection and scope " + own.id);
    assert.deepEqual(user.parameters, ["user-id", ...own.parameters]);
    const schema = evidence.groupSchemas?.get(own.id);
    assert(schema && schema === evidence.groupSchemas?.get(user.id), "review child schema " + own.id);
    const scopes = [scope];
    return { source: { ...own, documentation: [slug], scopes }, page: sourcePage + "#" + own.id, scopes,
      related: user.id, schema, depth: 1 };
  });
}
