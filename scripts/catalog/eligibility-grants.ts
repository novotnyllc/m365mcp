import assert from "node:assert/strict";
import type { Evidence, Source } from "./families.ts";
import { platformEvidence } from "./eligibility-platform.ts";
import { verifyRoutes } from "./eligibility-routes.ts";

export function assertGrantPages(pages: ReadonlyMap<string, string>) {
  for (const name of ["site", "list", "listitem"]) {
    assert(pages.get(name + "-post-permissions")?.includes("You can only use this method to create a new application permission;"),
      "review application grant restriction " + name);
  }
  const drive = pages.get("driveitem-post-permissions");
  assert(drive?.includes("For OneDrive for work or school and SharePoint Online, you can only use this method to create a new application permission.") &&
    drive.includes("permission with app-only access.") && drive.includes("[invite](./driveitem-invite.md)"),
  "review drive item application grant restriction");
}

const routes = new Map<string, string>();
type Owner = "site" | "list" | "listItem" | "driveItem";
const rules = new Map<string, { topic: string; owner: Owner; request: string }>();
const example = "/sites/f2d90359-865b-4b6c-8848-d2722dd630e5/lists/1d702d60-503c-4924-abfd-028c65fc89ed";
for (const version of ["v1.0", "beta"]) {
  function add(path: string, prefix: string | undefined, owner: Owner, reference: string) {
    const request = "POST " + reference + "/permissions";
    const id = version + ":" + (prefix ? prefix + ".CreatePermissions" : "api/" + owner.toLowerCase() + "-post-permissions.md#" + request);
    assert(!rules.has(id));
    routes.set(version + " POST " + path + "/permissions", id);
    rules.set(id, { topic: owner !== "driveItem" && path.includes("/sites/") ? "SharePoint" : "Files", owner, request });
  }
  function list(path: string, prefix: string) {
    // Beta publishes a literal example rather than a parameterized request.
    add(path, prefix, "list", version === "beta" ? example : "/sites/{}/lists/{}");
    add(path + "/items/{listItem-id}", prefix + ".items", "listItem", "/sites/{}/lists/{}/items/{}");
  }
  for (const [path, prefix] of [["/sites/{site-id}", "sites"], ["/groups/{group-id}/sites/{site-id}", "groups.sites"]] as const) {
    add(path, prefix, "site", "/sites/{}");
    add(path + "/getByPath(path='{path}')", prefix + ".getByPath", "site", "/sites/{}");
    list(path + "/lists/{list-id}", prefix + ".lists");
  }
  if (version === "beta") add(example, undefined, "list", example);
  list("/drives/{drive-id}/list", "drives.list");
  list("/shares/{sharedDriveItem-id}/list", "shares.list");
  add("/drives/{drive-id}/items/{driveItem-id}", "drives.items", "driveItem", "/drives/{}/items/{}");
  for (const owner of ["/me", "/users/{}", "/groups/{}", "/sites/{}"]) {
    const item = owner + "/drive/items/{}";
    add(item, undefined, "driveItem", item);
  }
}
verifyRoutes(routes, "17aca7d7e3ebe7b0c2e09410085774ced60aafa7fce81a8cbbbe78280a51e1a9");

export function applicationGrant(row: Source, input: Evidence) {
  const rule = rules.get(row.id);
  if (!rule || rule.topic !== row.topic || row.method !== "POST" || !row.path ||
      routes.get(row.version + " POST " + row.path) !== row.id || !input.apiRequests || !input.models || !input.resourcePages) return;
  const { owner, request } = rule;
  const slug = owner.toLowerCase() + "-post-permissions";
  const { api, resource, exclusion } = platformEvidence(input, row);
  const scopes = owner === "driveItem" ? ["Files.ReadWrite", "Files.ReadWrite.All", "Files.SelectedOperations.Selected",
    "ListItems.SelectedOperations.Selected", "Lists.SelectedOperations.Selected", "Sites.FullControl.All", "Sites.Manage.All",
    "Sites.ReadWrite.All", "Sites.Selected"] : owner === "site" ? [row.version === "beta" ? "Site.FullControl.All" : "Sites.FullControl.All"] :
    ["Sites.FullControl.All", "Sites.Manage.All", "Sites.ReadWrite.All"];
  api(slug, request, scopes);
  if (row.kind === "operation") {
    if (row.id !== row.version + ":" + row.operationId) return;
    const linked = row.operationId === "sites.CreatePermissions" || row.operationId === "sites.lists.CreatePermissions";
    const view = row.version === "beta" ? "beta" : "1.0";
    const url = linked ? "https://learn.microsoft.com/graph/api/" + slug + "?view=graph-rest-" + view : undefined;
    assert.equal(input.operationEvidence?.get(row.id)?.url, url, "review application grant reference " + row.id);
    const model = input.models.get(row.id);
    const byPath = row.path.includes("/getByPath(");
    const permission = "microsoft.graph.permission";
    assert(model?.request === permission && model.response === permission && model.target === permission + "CollectionResponse" &&
      model.parent === (byPath ? undefined : "microsoft.graph." + owner), "review grant target " + row.id);
    if (byPath) {
      resource("site", "[Get site by path]: ../api/site-getbypath.md");
      const id = row.version + ":" + (row.path.startsWith("/groups/") ? "groups.group." : "") + "sites.site.getByPath";
      assert.equal(input.models.get(id)?.parent, "microsoft.graph.site", "review grant site binding");
    }
    if (row.documentation.length || row.scopes.length) assert.deepEqual(row.documentation, [slug]);
  } else {
    assert(row.documentation === slug && row.request === request, "review grant request");
  }
  if (row.kind === "documentation" || row.documentation.length) assert.deepEqual(row.scopes, scopes);
  if (owner === "driveItem") {
    resource("permission", "permissions added by inviting specific users or groups to have access to the file.");
    api("driveitem-invite", "POST /drives/{}/items/{}/invite", ["Files.ReadWrite", "Files.ReadWrite.All", "Sites.ReadWrite.All"]);
    return exclusion("Creating a work or school drive item permission here grants application access. Embedded requires app-only access. User invitations use invite.");
  }
  return exclusion("POST to the " + owner + " permissions collection only creates an application grant. User sharing retains separate review.");
}

export const grantTasks = new Map<string, readonly string[]>();
for (const [id, { owner }] of rules) {
  if (owner === "driveItem") grantTasks.set(id, [id.slice(0, id.indexOf(":") + 1) + "drives.drive.items.driveItem.invite"]);
}
