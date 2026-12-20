import assert from "node:assert/strict";
import test from "node:test";
import { classify, documentationSource } from "../families.ts";
import { area, assertEvidence, resolutions } from "./people.ts";

function decide(request: string, page = "fixture") {
  return classify(area, documentationSource("v1.0", page, [], { topic: "People", subgroup: "fixtures", request }));
}

test("contact navigation keeps each mailbox and folder target distinct", () => {
  const routes = ["/me/contacts", "/me/contactFolders/{}/contacts", "/me/contactFolders/{}/childFolders/{}/contacts",
    "/me/contactFolders/{}/childFolders/{}/.../contacts", "/users/{}/contacts", "/contacts"];
  const targets = routes.map(path => decide("GET " + path)?.target);
  assert(!targets.includes(undefined));
  assert.equal(new Set(targets).size, routes.length);
  assert.equal(decide("POST /me/contacts")?.effect, "create");
  assert.equal(decide("DELETE /me/contacts/{}")?.effect, "delete");
  assert.equal(decide("POST /me/contacts/{}/permanentDelete")?.effect, "permanent delete");
  assert.equal(decide("GET /me/contactFolders/{}/contacts/{}/extensions")?.task, "list contact extensions");
});

test("photo bytes, metadata, profile entries and reporting relationships retain their own purpose", () => {
  assert.equal(decide("GET /me/contacts/{}/photo")?.task, "get photo metadata");
  assert.equal(decide("GET /me/contacts/{}/photo/$value")?.task, "get photo content");
  assert.equal(decide("PUT /groups/{}/photo/$value")?.effect, "replace");
  assert.notEqual(decide("GET /groups/{}/photos")?.target, decide("GET /users/{}/joinedGroups/{}/photos")?.target);
  assert.equal(decide("PATCH /me/profile/skills/{}")?.task, "edit profile skills");
  assert.equal(decide("GET /me/people")?.task, "list relevant people");
  assert.equal(decide("GET /me/directReports")?.task, "list direct reports");
  assert.equal(decide("GET /me/manager")?.effect, "read");
});

test("membership checks, membership changes and administration are separate", () => {
  assert.equal(decide("POST /contacts/{}/checkMemberGroups")?.effect, "read");
  assert.equal(decide("POST /me/distributionLists/{}/addMembers")?.effect, "add members");
  assert.equal(decide("POST /me/distributionLists/{}/deleteMembers")?.effect, "remove members");
  assert.equal(decide("POST /contacts/{}/retryServiceProvisioning")?.effect, "provision");
  assert.equal(decide("GET /contacts", "orgcontact-list")?.status, "excluded");
  assert.equal(decide("GET /contacts", "unrelated")?.status, "review");
  assert.equal(decide("PUT /users/{}/manager/$ref", "user-post-manager")?.status, "excluded");
  assert.equal(decide("GET /contacts/{}", "orgcontact-get")?.status, undefined);
  for (const request of ["POST /me/people", "PATCH /me/manager", "GET /me/profile/unknown",
    "POST /contacts/{}/notify", "POST /me/contacts/{}/send", "GET /groups/{}/contacts"]) {
    assert.equal(decide(request), undefined);
  }
});

test("a selected user cannot stand in for a shared folder grant", () => {
  const folder = "/users/{}/contactFolders/{}";
  assert.match(decide("GET /users/{}/contactFolders")?.reason ?? "", /discovery/);
  for (const suffix of ["", "/contacts", "/contacts/{}"]) {
    const decision = decide("GET " + folder + suffix);
    assert.notEqual(decision?.status, "excluded");
    assert.match(decision?.reason ?? "", /Contacts\.Read\.Shared.*owner/);
  }
  assert.equal(decide("GET /me/contactFolders/{}/contacts")?.reason, undefined);
  assert.equal(decide("GET " + folder + "/contacts/{}/photo")?.reason, undefined);
  const shared = resolutions.filter(proof => proof.kind !== "excluded" && proof.path.includes("/contactFolders") && proof.target === "users" && proof.scope === "Contacts.Read.Shared");
  assert.equal(shared.length, 3);
  for (const proof of shared) {
    assert(proof.kind === "omission");
    assert.equal(proof.documentation, "outlook-get-shared-contacts-folders");
    assert.equal(proof.scope, "Contacts.Read.Shared");
    assert.equal(proof.method, "GET");
    assert.equal(proof.sourceId, "v1.0:concepts/" + proof.documentation + ".md#GET " + proof.path);
    const controls = JSON.parse(proof.preconditions);
    assert.deepEqual(controls.consumes.userId, { kind: "people.member", from: ["people.directory.member"] });
    assert.equal(controls.sharedHelpers[0].authority, "people.directory.member");
    if (proof.path === folder) {
      assert.deepEqual(JSON.parse(proof.projection), { id: "id" });
      assert.equal(controls.args.knownFolder, "id");
    } else {
      assert.equal(controls.sharedHelpers[1].authority, "people.shared.folder");
      assert.deepEqual(controls.matchArgs, { parentFolderId: "folderId" });
    }
  }
});

test("approved contacts changes have no directory target, delivery, sharing or unguarded deletion", () => {
  const writes = resolutions.filter(proof => proof.kind !== "excluded" && proof.effect === "write");
  assert.equal(writes.length, 7);
  for (const proof of writes) {
    assert(proof.kind === "selected");
    assert.equal(proof.scope, "Contacts.ReadWrite");
    assert.equal(proof.target, "me");
    const plan = JSON.parse(proof.preconditions);
    assert.deepEqual(plan.fields, proof.method === "DELETE" ? [] :
      proof.method === "POST" && proof.path.endsWith("/contacts") ? ["givenName", "surname"] : ["displayName"]);
    if (proof.method === "DELETE") assert.equal(plan.guard, "etag");
    if (proof.method === "PATCH") assert.equal(plan.guard, "reread");
    const reviews = proof.preflights ?? [];
    assert.equal(reviews.length, proof.path.includes("{") ? 1 : 0);
    for (const get of reviews) {
      assert.equal(get.scope, "Contacts.Read");
      assert.equal(get.consumer, proof.sourceId.split(":")[1]);
      assert.equal(get.sourceId, proof.version === "beta" ? "beta:me.GetContactFolders" : "v1.0:me.GetContacts");
      if (proof.version === "beta") assert.equal(JSON.parse(get.preconditions).customContactFolder, true);
    }
  }
});

test("organization-wide counts, sync and read-only directory changes preserve targeted contact reads", () => {
  for (const version of ["v1.0", "beta"]) {
    for (const [operationId, method, path] of [
      ["contacts.GetCount-60f9", "GET", "/contacts/$count"],
      ["contacts.delta", "GET", "/contacts/delta()"],
      ["contacts.orgContact.UpdateOrgContact", "PATCH", "/contacts/{orgContact-id}"],
      ["contacts.orgContact.DeleteOrgContact", "DELETE", "/contacts/{orgContact-id}"],
      ["contacts.orgContact.restore", "POST", "/contacts/{orgContact-id}/restore"],
    ] as const) {
      const row = { kind: "operation", version, id: version + ":" + operationId, operationId, method, path,
        topic: "People", subgroup: "Directory", documentation: [], grouped: [], scopes: [], selector: "directory",
        unusual: false, body: false, parameters: [] } as const;
      const decision = classify(area, row);
      assert(decision?.status === "excluded");
      assert.equal(decision.evidence, "https://learn.microsoft.com/en-us/graph/api/resources/orgcontact?view=graph-rest-" + version);
      assert.notEqual(classify(area, { ...row, operationId: "unverified" })?.status, "excluded");
      assert.notEqual(classify(area, { ...row, path: "/contacts/{orgContact-id}", method: "GET" })?.status, "excluded");
    }
  }
  for (const path of ["/contacts/{}/manager", "/contacts/{}/memberOf", "/contacts/{}/directReports", "/me/contacts"]) {
    assert.notEqual(decide("GET " + path)?.status, "excluded");
  }
});

test("each selected colleague read retains its delegated permission and separate member rechecks", () => {
  const colleagues = resolutions.filter(proof => proof.kind !== "excluded" && proof.transportId.startsWith("people.colleague."));
  assert.equal(colleagues.length, 45);
  for (const proof of colleagues) {
    assert(proof.kind === "selected" || proof.kind === "alternate");
    assert.equal(proof.scope, proof.path.includes("/photo") ? "ProfilePhoto.Read.All" :
      proof.path.endsWith("/directReports") ? "User.ReadBasic.All" : "User.Read.All");
    assert.equal(proof.effect, "read");
    assert.match(proof.path, /^\/users\/\{user-id\}\//);
    const controls = JSON.parse(proof.preconditions);
    assert.equal(controls.sharedResource, "people");
    assert.deepEqual(controls.sharedSelect, proof.path.includes("/profile/") ? ["allowedAudiences"] : undefined);
    assert.deepEqual(controls.consumes.userId, { kind: "people.member", from: ["people.directory.member"] });
    assert.equal(controls.sharedHelpers[0].authority, "people.directory.member");
    assert.equal(controls.sharedHelpers[0].scope, "User.Read.All");
  }
});

test("other-member profile administration requires an exact page, target, method and grant", () => {
  const row = {
    kind: "operation", version: "beta", topic: "People", subgroup: "Profile", id: "beta:users.profile.UpdatePositions",
    operationId: "users.profile.UpdatePositions", method: "PATCH", path: "/users/{user-id}/profile/positions/{workPosition-id}",
    documentation: ["workposition-update"], grouped: [], scopes: ["User.ReadWrite", "User.ReadWrite.All"],
    selector: "user", unusual: false, body: true, parameters: [],
  } as const;
  const decision = classify(area, row);
  assert(decision?.status === "excluded");
  assert.equal(decision.evidence, "workposition-update");
  for (const change of [
    { path: "/me/profile/positions/{workPosition-id}" }, { version: "v1.0" }, { scopes: ["User.ReadWrite"] },
    { method: "GET" }, { operationId: "users.profile.UpdateNotes", path: "/users/{user-id}/profile/notes/{personAnnotation-id}" },
    { documentation: ["profile-get"] }, { method: "DELETE" }, { path: "/users/{user-id}/contacts/{contact-id}" },
  ]) assert.notEqual(classify(area, { ...row, ...change })?.status, "excluded");
  const photo = { ...row, method: "PUT", path: "/users/{user-id}/photo/$value", operationId: "users.UpdatePhotoContent",
    scopes: ["User.ReadWrite.All", "ProfilePhoto.ReadWrite.All"], documentation: ["profilephoto-update"] };
  assert.equal(classify(area, photo)?.status, "excluded");
  for (const path of ["/me/photo/$value", "/users/{user-id}/contacts/{contact-id}/photo/$value", "/groups/{group-id}/photo/$value"]) {
    assert.notEqual(classify(area, { ...photo, path })?.status, "excluded");
  }
});

test("directory exclusions stop on absent or changed read-only resource evidence", () => {
  const evidence = { sources: [], pageScopes: new Map(), resourcePages: new Map<string, string>() };
  assert.throws(() => assertEvidence(evidence), /review colleague profile audience/);
  for (const slug of ["skillproficiency", "languageproficiency", "workposition", "projectparticipation",
    "personcertification", "educationalactivity", "itempublication", "personaward", "itempatent"]) {
    evidence.resourcePages.set("beta:resources/" + slug + ".md", "|allowedAudiences|String|`organization`, `everyone`|");
  }
  assert.throws(() => assertEvidence(evidence), /review organizational contact/);
  const page = "Organizational contacts are managed by an organization's administrators. " +
    "read-only in Microsoft Graph ../api/orgcontact-list.md ../api/orgcontact-delta.md";
  for (const version of ["v1.0", "beta"]) evidence.resourcePages.set(version + ":resources/orgcontact.md", page);
  assert.throws(() => assertEvidence(evidence), /changed organization contact inventory/);
  const op = { kind: "operation", version: "v1.0", topic: "People", subgroup: "Photos", id: "v1.0:me.UpdatePhoto",
    operationId: "me.UpdatePhoto", method: "PATCH", path: "/me/photo", documentation: [], grouped: [], scopes: [],
    selector: "me", unusual: false, body: true, parameters: [] } as const;
  const photo = { ...evidence, sources: [op] };
  assert.throws(() => assertEvidence(photo), /review JSON photo metadata/);
  const schema = "microsoft.graph.profilePhoto";
  const models = new Map([[op.id, { request: schema, response: schema }]]);
  const requests = new Set(["PUT /me/photo/$value", "PUT /groups/{}/photo/$value", "PATCH /me/contacts/{}/photo/$value"]);
  const apiRequests = new Map([["v1.0:api/profilephoto-update.md", requests]]);
  const properties = "## Properties\n|Property|Type|Description|\n|---|---|---|\n|id|string|Read-only.|\n" +
    "|height|int32|The height of the photo. Read-only.|\n|width|int32|The width of the photo. Read-only.|\n";
  evidence.resourcePages.set("v1.0:resources/profilephoto.md", properties);
  const verify = () => assertEvidence({ ...photo, models, apiRequests });
  assert.throws(verify, /changed organization contact inventory/);
  requests.add("PATCH /me/photo");
  assert.throws(verify, /review JSON photo metadata/);
  requests.delete("PATCH /me/photo");
  evidence.resourcePages.set("v1.0:resources/profilephoto.md", properties + "|caption|string|Editable.|");
  assert.throws(verify, /review JSON photo metadata/);
  evidence.resourcePages.set("beta:resources/orgcontact.md", page.replace("read-only", "editable"));
  assert.throws(() => assertEvidence(evidence), /review organizational contact/);
});

test("unsupported contact photo deletion and administrator methods do not remove user tasks", () => {
  const op = { kind: "operation", version: "v1.0", topic: "People", subgroup: "Photos", id: "fixture",
    operationId: "me.contacts.DeletePhotoContent", method: "DELETE", path: "/me/contacts/{contact-id}/photo/$value",
    documentation: [], grouped: [], scopes: [], selector: "me", unusual: false, body: false, parameters: [] } as const;
  const photo = classify(area, op);
  assert(photo?.status === "excluded");
  assert.match(photo.evidence, /resources\/profilephoto/);
  for (const change of [{ method: "GET" }, { method: "PUT" }, { path: "/me/photo/$value" }, { path: "/groups/{group-id}/photo/$value" },
    { documentation: ["new-evidence"] }]) assert.notEqual(classify(area, { ...op, ...change })?.status, "excluded");
  const manager = { ...op, operationId: "me.DeleteRefManager", path: "/me/manager/$ref" };
  assert.equal(classify(area, manager)?.status, "excluded");
  assert.notEqual(classify(area, { ...manager, method: "GET" })?.status, "excluded");
  const tenant = { ...op, operationId: "copilot.settings.GetPeople", path: "/copilot/settings/people", method: "GET" };
  assert.equal(classify(area, { ...tenant, version: "beta" })?.status, "excluded");
  assert.notEqual(classify(area, tenant)?.status, "excluded");
});

test("only generated JSON photo updates are excluded, preserving content changes and metadata reads", () => {
  for (const version of ["v1.0", "beta"]) {
    for (const [operationId, path] of [
      ["me.UpdatePhoto", "/me/photo"],
      ["groups.UpdatePhoto", "/groups/{group-id}/photo"],
      ["users.contactFolders.contacts.UpdatePhoto", "/users/{user-id}/contactFolders/{contactFolder-id}/contacts/{contact-id}/photo"],
    ] as const) {
      const row = { kind: "operation", version, topic: "People", subgroup: "Photos", id: version + ":" + operationId,
        operationId, method: "PATCH", path, documentation: [], grouped: [], scopes: [], selector: path.split("/")[1]!,
        unusual: false, body: true, parameters: [] } as const;
      const decision = classify(area, row);
      assert(decision?.status === "excluded");
      assert.match(decision.reason, /read-only metadata/);
      for (const edit of [{ path: path + "/$value" }, { method: "GET" }, { body: false }, { operationId: "new" },
        { documentation: ["profilephoto-update"] }, { scopes: ["Contacts.ReadWrite"] }]) {
        assert.notEqual(classify(area, { ...row, ...edit })?.status, "excluded");
      }
    }
  }
});

test("directory synchronization, schema inventory and provisioning are scoped to exact contact methods", () => {
  for (const [version, method, name, suffix] of [
    ["v1.0", "GET", "GetOnPremisesSyncBehavior", "{orgContact-id}/onPremisesSyncBehavior"],
    ["v1.0", "PATCH", "UpdateOnPremisesSyncBehavior", "{orgContact-id}/onPremisesSyncBehavior"],
    ["v1.0", "DELETE", "DeleteOnPremisesSyncBehavior", "{orgContact-id}/onPremisesSyncBehavior"],
    ["v1.0", "POST", "getAvailableExtensionProperties", "getAvailableExtensionProperties"],
    ["v1.0", "POST", "validateProperties", "validateProperties"],
    ["beta", "POST", "validateProperties", "validateProperties"],
    ["beta", "POST", "getUserOwnedObjects", "getUserOwnedObjects"],
  ] as const) {
    const operationId = "contacts." + name;
    const row = { kind: "operation", version, topic: "People", subgroup: "Directory", id: version + ":" + operationId,
      operationId, method, path: "/contacts/" + suffix, documentation: [], grouped: [], scopes: [], selector: "contacts",
      unusual: false, body: method === "PATCH" || method === "POST", parameters: [] } as const;
    const decision = classify(area, row);
    assert(decision?.status === "excluded" && decision.evidence.endsWith("graph-rest-" + version));
    for (const edit of [{ operationId: "new" }, { version: "other" }, { body: !row.body }, { documentation: ["new"] },
      { path: "/contacts/getByIds" }, { path: "/contacts/{orgContact-id}/memberOf" }]) {
      assert.notEqual(classify(area, { ...row, ...edit })?.status, "excluded");
    }
  }
});

test("self profile visibility reads use their own item route, grant and protected collection", () => {
  for (const name of ["account", "addresses", "anniversaries", "notes", "webAccounts", "websites"]) {
    const op = "people.profile." + name;
    const list = resolutions.find(row => row.kind !== "excluded" && row.transportId === op);
    const item = resolutions.find(row => row.kind !== "excluded" && row.transportId === op + ".visibility");
    assert(list?.kind === "selected" && item?.kind === "selected");
    for (const proof of [list, item]) {
      assert.equal(proof.method, "GET");
      assert.equal(proof.scope, "User.Read");
      assert.equal(proof.target, "me");
      assert.equal(proof.version, "beta");
    }
    assert.equal(list.path, "/me/profile/" + name);
    assert(item.path.startsWith(list.path + "/{"));
    assert.deepEqual(JSON.parse(list.preconditions).produces, { field: "id", kind: op });
    assert.deepEqual(JSON.parse(item.preconditions).consumes, { entryId: { kind: op, from: [op] } });
    assert.deepEqual(Object.keys(JSON.parse(item.projection)), ["id", "allowedAudiences", "lastModifiedDateTime"]);
  }
});

test("entry visibility uses distinct selector authorities on exactly thirteen existing profile collections", () => {
  const lists = resolutions.filter(row => row.kind === "selected" && row.target === "me" && row.siblings?.length);
  assert.equal(lists.length, 13);
  for (const list of lists) {
    assert(list.kind === "selected" && list.siblings?.length === 1);
    const selector = list.siblings[0];
    assert(selector);
    assert.equal(selector.transportId, list.transportId + ".select");
    assert.equal(selector.authority, selector.transportId);
    assert.equal(selector.sourceId, list.sourceId);
    assert.equal(selector.scope, "User.Read");
    assert.equal(selector.path, list.path);
    assert.equal(JSON.parse(list.preconditions).produces, undefined);
    assert.deepEqual(JSON.parse(selector.preconditions), { produces: { field: "id", kind: selector.transportId } });
    const item = resolutions.find(row => row.kind === "selected" && row.transportId === list.transportId + ".visibility");
    assert(item?.kind === "selected");
    assert(item.path.startsWith(list.path + "/{"));
    assert.deepEqual(JSON.parse(item.preconditions).consumes,
      { entryId: { kind: selector.transportId, from: [selector.transportId] } });
    assert.deepEqual(Object.keys(JSON.parse(item.projection)), ["id", "allowedAudiences", "lastModifiedDateTime"]);
  }
});

test("personal mailbox and suggestion alternatives preserve every field, right, prerequisite and target", () => {
  const rows = resolutions.filter(proof => proof.kind !== "excluded" &&
    (proof.transportId.startsWith("people.personal.") ||
      /^people\.contacts\.(?:folderNames?|categories|folderChanges|changes)$/.test(proof.transportId)));
  assert.equal(rows.length, 46);
  assert.equal(rows.filter(row => row.kind === "alternate").length, 22);
  assert.equal(rows.filter(row => row.kind === "omission").length, 9);
  assert.equal(rows.filter(row => row.kind === "selected").length, 15);
  for (const row of rows) {
    assert(row.kind !== "excluded");
    assert.equal(row.scope, row.transportId === "people.personal.suggestions" ? "People.Read" : "Contacts.Read");
    assert.equal(row.method, "GET");
    assert.equal(row.effect, "read");
    const p = JSON.parse(row.preconditions);
    assert.equal(p.ownPeople, row.target === "users" ? true : undefined);
    assert.equal(p.sharedResource, undefined);
    assert.equal(p.args?.userId, undefined);
    assert.equal(p.ids?.["user-id"], undefined);
    if (row.path.endsWith("/delta")) {
      assert.equal(p.outlookDelta, "contacts");
      assert.equal(p.outlookDeltaMarker, "series-v1");
      assert.equal(p.skipTop, true);
      assert.equal(p.pagingKey, "$skiptoken");
      assert.equal(p.mailDeltaPrefer, "odata.maxpagesize=10");
    }
    if (row.kind !== "alternate") continue;
    const original = rows.find(stable => stable.sourceId === row.sourceId.replace(/^beta:/, "v1.0:"));
    assert(original?.kind === "selected" || original?.kind === "omission");
    for (const key of ["target", "path", "projection", "preconditions", "transportId", "scope", "documentation",
      "method", "paging", "effect", "authority"] as const) assert.equal(row[key], original[key]);
  }
});

test("photo proofs keep rendition, direct group membership, and stable peer requirements across versions", () => {
  const photos = resolutions.filter(r => r.kind !== "excluded" &&
    (r.transportId.startsWith("people.groups.") || ["people.colleague.image", "people.colleague.sizedPhoto",
      "people.profile.sizedPhoto"].includes(r.transportId)));
  assert.equal(photos.length, 16);
  for (const row of photos) {
    assert(row.kind === "alternate" || row.kind === "selected" || row.kind === "omission");
    assert.equal(row.scope, row.target === "me" ? "User.Read" : "ProfilePhoto.Read.All");
    const p = JSON.parse(row.preconditions);
    const group = row.transportId.startsWith("people.groups.");
    const content = row.path.endsWith("/$value");
    assert.deepEqual(JSON.parse(row.projection), content ? { base64: "string", mediaType: "string" } :
      { width: "number", height: "number" });
    assert.equal(p.binary, content ? "photo" : undefined);
    if (group) {
      assert.deepEqual(p.consumes, { groupId: { kind: "mail.group", from: ["mail.groups.memberships"] } });
      assert.equal(p.groupMailHelpers.length, 1);
      assert.equal(p.groupMailHelpers[0].scope, "GroupMember.Read.All");
      assert.equal(p.groupMailHelpers[0].path, "/me/memberOf");
      assert.equal(p.ownPeople, row.target === "users" ? true : undefined);
    }
    if (row.kind === "alternate") {
      const stable = photos.find(r => r.sourceId === row.sourceId.replace(/^beta:/, "v1.0:"));
      assert(stable && stable.kind !== "excluded");
      assert.equal(row.preconditions, stable.preconditions);
      assert.equal(row.projection, stable.projection);
      assert.equal(row.paging, stable.paging);
    }
  }
});

test("colleague business channels keep private profile data out of the subresource projection", () => {
  const peers = resolutions.filter(r => r.kind === "selected" && r.path.startsWith("/users/{user-id}/profile/"));
  assert.equal(peers.length, 34);
  for (const row of peers) {
    assert(row.kind === "selected");
    assert.doesNotMatch(row.path, /\/(anniversaries|notes)(\/|$)/);
    const projected = row.siblings?.[0] ?? row;
    const p = JSON.parse(projected.preconditions);
    assert.doesNotMatch(projected.projection,
      /"(?:number|address|street|postalCode|city|userPrincipalName|source|createdBy|description|manager|webUrl|userId|client|credentialId)"/);
    assert.deepEqual(p.sharedSelect, ["allowedAudiences"]);
    assert.equal(p.sharedHelpers[0].authority, "people.directory.member");
    assert.equal(projected.scope, "User.Read.All");
    if (projected.paging === "single") {
      const op = projected.transportId.replace(/\.detail$/, ".select");
      assert.deepEqual(p.consumes.entryId, { kind: op, from: [op], parents: ["userId"] });
    } else {
      assert.deepEqual(p.produces, { field: "id", kind: projected.transportId });
      assert(projected.transportId.endsWith(".select"));
    }
  }
});
