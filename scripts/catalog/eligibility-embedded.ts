import assert from "node:assert/strict";
import { platformEvidence } from "./eligibility-platform.ts";
import { verifyRoutes } from "./eligibility-routes.ts";
import type { Evidence, Source } from "./families.ts";

type Task = "type" | "registration" | "migration" | "provisioning" | "retention";
const storage = "/storage/fileStorage";
const routes = new Map<string, string>();
const tasks = new Map<string, Task>();
for (const version of ["v1.0", "beta"]) {
  function add(task: Task, owner: string, suffix: string, methods: string, kind = "operation") {
    for (const verb of methods.split(" ")) {
      const key = [version, kind, verb, storage + suffix].join(" ");
      assert(!routes.has(key));
      routes.set(key, owner);
      tasks.set(key, task);
    }
  }
  function collection(task: Task, parent: string, suffix: string, type: string, id = type + "-id") {
    add(task, parent, suffix, "GET POST");
    add(task, type + "CollectionResponse", suffix + "/$count", "GET");
    const item = suffix + "/{" + id + "}";
    add(task, parent, item, "GET PATCH DELETE");
    return item;
  }

  const type = collection("type", "fileStorage", "/containerTypes", "fileStorageContainerType");
  if (version === "beta") {
    const permission = collection("type", "fileStorageContainerType", type + "/permissions", "permission");
    for (const command of ["grant", "revokeGrants"]) add("type", "permission", permission + "/" + command, "POST");
  }
  const registration = collection("registration", "fileStorage", "/containerTypeRegistrations", "fileStorageContainerTypeRegistration");
  collection("registration", "fileStorageContainerTypeRegistration", registration + "/applicationPermissionGrants",
    "fileStorageContainerTypeAppPermissionGrant", "fileStorageContainerTypeAppPermissionGrant-appId");
  add("registration", "filestorage-post-containertyperegistrations", "/containerTypeRegistrations/{}", "PUT", "documentation");
  add("registration", "filestoragecontainertyperegistration-post-applicationpermissiongrants",
    "/containerTypeRegistrations/{}/applicationPermissionGrants/{}", "PUT", "documentation");

  // Limit this to management of the container as a unit. Its drive, deleted
  // items, user access, columns, custom properties and file data stay separate.
  for (const root of ["/containers", "/deletedContainers"]) {
    const item = root + "/{fileStorageContainer-id}";
    add("provisioning", "fileStorage", root, "POST");
    add("provisioning", "fileStorage", item, "DELETE");
    const lifecycle = ["activate", "permanentDelete", "restore", "lock", "unlock"];
    if (version === "beta") lifecycle.push("archive", "unarchive", "transferPrincipalOwnership");
    for (const action of lifecycle) add("provisioning", "fileStorageContainer", item + "/" + action, "POST");
    add("migration", "fileStorageContainer", item + "/provisionMigrationContainers", "POST");
    const job = collection("migration", "fileStorageContainer", item + "/migrationJobs", "sharePointMigrationJob");
    collection("migration", "sharePointMigrationJob", job + "/progressEvents", "sharePointMigrationEvent");
  }
  add("retention", "filestoragecontainer-update-recyclebinsettings", "/containers/{}/recycleBin/settings", "PATCH", "documentation");
}
verifyRoutes(routes, "8be389ca8694e109de64eb290c0b3475dc29769b2a254320d7f2ff961f30b6c8");

const container = ["FileStorageContainer.Selected"];
const registration = ["FileStorageContainerTypeReg.Manage.All", "FileStorageContainerTypeReg.Selected"];
const type = ["FileStorageContainerType.Manage.All"];

export function embeddedAdministration(row: Source, input: Evidence) {
  if (row.topic !== "Files" || !input.resourcePages || !row.path || !row.method) return;
  const key = [row.version, row.kind, row.method, row.path].join(" ");
  const task = tasks.get(key);
  if (!task) return;
  const owner = routes.get(key);
  if (row.kind === "operation") {
    if (!row.operationId.startsWith("storage.fileStorage.") || !input.models) return;
    assert.equal(input.models.get(row.id)?.parent, "microsoft.graph." + owner, "review Embedded owner " + row.id);
  } else if (row.documentation !== owner || row.request !== row.method + " " + row.path) return;
  const { resource, api, exclusion } = platformEvidence(input, row);
  resource("filestoragecontainertype", "Associates a SharePoint Embedded application",
    "defines settings, access privileges, and billing accountability.");
  const references = row.kind === "operation" ? row.documentation : [row.documentation];
  const request = row.method + " " + row.path.replace(/\{[\w-]+\}/g, "{}");
  // Check every direct permission reference too. Unlinked generated paths
  // inherit no scopes from the product-level anchors below.
  const expected = task === "registration" ? registration : task === "type" ? type :
    task === "provisioning" ? ["FileStorageContainer.Manage.All", ...container] : container;
  if (references.length) {
    assert(row.scopes.length && row.scopes.every(scope => expected.includes(scope)), "review Embedded scopes " + row.id);
    for (const slug of references) api(slug, request, [...row.scopes]);
  } else assert(!row.scopes.length, "unexpected Embedded scope without reference " + row.id);

  if (task === "type") {
    if (row.path.includes("/permissions")) resource("filestoragecontainertype", "who has access to manage the container type.");
    api("filestorage-post-containertypes", "POST " + storage + "/containerTypes", type);
    return exclusion("SharePoint Embedded container types define application storage configuration, management privileges and billing.");
  }
  if (task === "registration") {
    resource("filestoragecontainertyperegistration", "registered on a consuming tenant", "Access privileges of applications on containers.");
    api("filestorage-post-containertyperegistrations", "PUT " + storage + "/containerTypeRegistrations/{}", registration);
    return exclusion("This registers a SharePoint Embedded container type in a consuming tenant or administers its application grants.");
  }
  resource("filestoragecontainer", "Each container must have only one container type.", "access them via an application.");
  if (task === "retention") {
    resource("recyclebinsettings", "Recycle bin retention period override in days for deleted content.");
    return exclusion("This configures retention policy for the SharePoint Embedded container's recycle bin.");
  }
  resource("filestorage", "The collection of active **fileStorageContainer** resources.",
    "The collection of deleted **fileStorageContainer** resources.");
  if (task === "migration") {
    resource("filestoragecontainer", "The collection of **sharePointMigrationJob** objects local to the container.");
    resource("sharepointmigrationjob", "A migration import job moves content to SharePoint.",
      "A collection of migration events that reflects the job status changes.");
    api("filestoragecontainer-post-migrationjobs", "POST " + storage + "/containers/{}/migrationJobs", container);
    return exclusion("This administers SharePoint Embedded migration infrastructure, queued jobs or their progress events.");
  }
  resource("filestoragecontainer", "Containers are created as inactive and require activation.", "Indicates the lock state");
  resource("filestoragecontainertyperegistration", "This registration is required to be able to create [containers]");
  api("filestoragecontainer-post", "POST " + storage + "/containers", container);
  return exclusion("The target is provisioning, control or retirement of a whole application storage container in SharePoint Embedded.");
}
