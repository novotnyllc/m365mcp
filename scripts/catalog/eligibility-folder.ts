import assert from "node:assert/strict";
import type { Evidence, Source } from "./families.ts";
import { platformEvidence } from "./eligibility-platform.ts";
import { requestKey } from "./eligibility-restrictions.ts";
import { verifyRoutes } from "./eligibility-routes.ts";

// The stream belongs to the folder itself. A child, a path addressed from
// root, or the root of a sharedDriveItem can be a file and needs its own review.
const routes = new Map<string, string>();
const folders = new Map<string, string>();
for (const version of ["v1.0", "beta"]) {
  const teams = ["/teams/{team-id}", "/groups/{group-id}/team"];
  if (version === "v1.0") teams.push("/me/joinedTeams/{team-id}", "/users/{user-id}/joinedTeams/{team-id}");
  const channels = teams.flatMap(team => [team + "/primaryChannel", team + "/channels/{channel-id}"]);
  channels.push("/teamwork/deletedTeams/{deletedTeam-id}/channels/{channel-id}");
  for (const owner of [...channels, "/drives/{drive-id}"]) {
    const property = owner.startsWith("/drives/") ? "root" : "filesFolder";
    const prefix = version + ":" + owner.split("/").filter(s => s && !s.startsWith("{")).join(".") + ".";
    const suffix = property === "root" ? "Root" : "FilesFolder";
    for (const stream of version === "beta" ? ["content", "contentStream"] : ["content"]) {
      for (const [method, verb] of [["GET", "Get"], ["PUT", "Update"], ["DELETE", "Delete"]] as const) {
        const id = prefix + verb + suffix + (stream === "content" ? "Content" : "ContentStream");
        routes.set(version + " " + method + " " + owner + "/" + property + "/" + stream, id);
        folders.set(id, prefix + "Get" + suffix);
      }
    }
  }
}
verifyRoutes(routes, "94fc178eaa574be3020d10bffa8b0e694ebd00fc3b2970b0f6e44305e0963bcb");

export function folderStream(row: Source, input: Evidence, documented: ReadonlySet<string>) {
  if (row.kind !== "operation" || !input.models || !input.resourcePages || !input.apiRequests ||
      row.documentation.length || row.scopes.length || input.operationEvidence?.get(row.id)?.url) return;
  const request = row.method + " " + row.path;
  if (routes.get(row.version + " " + request) !== row.id || row.id !== row.version + ":" + row.operationId ||
      documented.has(requestKey(row.version, request))) return;
  const drive = row.path.startsWith("/drives/");
  if (row.topic !== (drive ? "Files" : "Teams")) return;
  const folder = folders.get(row.id);
  assert(folder);
  const model = input.models.get(folder);
  const item = "microsoft.graph.driveItem";
  assert(model?.parent === (drive ? "microsoft.graph.drive" : "microsoft.graph.channel") &&
    model.response === item && model.target === item && input.models.get(row.id)?.parent === item,
  "review folder stream owner " + row.id);

  const { resource, api, exclusion } = platformEvidence(input, row);
  if (drive) resource("drive", "The root folder of the drive. Read-only.");
  else {
    resource("channel", "Retrieves the details of the SharePoint folder where the files for the channel are stored.",
      "Metadata for the location where the channel's files are stored.");
    api("channel-get-filesfolder", "GET /teams/{}/channels/{}/filesFolder", ["Files.Read", "Files.Read.All", "Files.ReadWrite",
      "Files.ReadWrite.All", "Group.Read.All", "Group.ReadWrite.All", "Sites.Read.All", "Sites.ReadWrite.All"]);
  }
  const stream = row.path.endsWith("/contentStream") ? "contentStream" : "content";
  const field = stream === "content" && row.version === "beta" ? "content (deprecated)" : stream;
  const page = input.resourcePages.get(row.version + ":resources/driveitem.md");
  const property = page?.split("\n").filter(line => line.startsWith("| " + field + " ") &&
    line.includes("| Stream ") && line.includes("The content stream, if the item represents a file."));
  assert.equal(property?.length, 1, "review driveItem stream facet " + field);
  resource("driveitem", "File metadata, if the item is a file.", "Folder metadata, if the item is a folder.");
  api("driveitem-get-" + stream.toLowerCase(), "GET /drives/{}/items/{}/" + stream,
    ["Files.Read", "Files.Read.All", "Files.ReadWrite", "Files.ReadWrite.All", "Sites.Read.All", "Sites.ReadWrite.All"]);
  return exclusion((drive ? "drive.root" : "channel.filesFolder") + " identifies a folder. The " + row.method +
    " targets its own " + stream + " property, which driveItem defines only for files.");
}

export const folderTasks = new Map<string, readonly string[]>();
for (const [id, folder] of folders) {
  const prefix = id.slice(0, id.indexOf(":") + 1);
  folderTasks.set(id, [folder, prefix + "drives.GetItemsContent", prefix + "drives.UpdateItemsContent",
    ...(id.endsWith("ContentStream") ? [prefix + "drives.GetItemsContentStream"] : [])]);
}
