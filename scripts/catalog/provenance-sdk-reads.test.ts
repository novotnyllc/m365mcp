import assert from "node:assert/strict";
import test from "node:test";
import type { Evidence, Source } from "./families.ts";
import { sdkReadEvidence, sdkReadSamples } from "./provenance-sdk-reads.ts";

function fixture() {
  const files = new Map<string, string>();
  const sources: Source[] = [];
  const groupSchemas = new Map<string, string>();
  const pageScopes = new Map<string, string[]>();
  function add(operationId: string, topic: string, path: string, slug: string, scope: string, sample: string,
    http: string, statement: string, digest: string, extra = "") {
    const id = "v1.0:" + operationId;
    const count = path.endsWith("/$count");
    sources.push({ id, version: "v1.0", kind: "operation", topic, subgroup: "reads", operationId, path, method: "GET",
      parameters: count ? ["group-id", "ConsistencyLevel"] : [], selector: "id", body: false, unusual: false,
      scopes: [], documentation: [], grouped: [] });
    groupSchemas.set(id, digest);
    const table = "includes/permissions/" + slug + "-permissions.md";
    const samplePath = "includes/snippets/csharp/" + sample + "-csharp-snippets.md";
    const permission = "|Delegated (work or school account)|" + scope + "|";
    const hosted = path.endsWith("/$value");
    pageScopes.set("v1.0:api/" + slug + ".md", hosted ? ["ChannelMessage.Read.All", scope] : [scope]);
    files.set(table, permission);
    files.set("api/" + slug + ".md", [
      hosted ? "### Permissions for chat\n|Delegated (work or school account)| Chat.Read, Chat.ReadWrite|" :
        "[!INCLUDE [permissions-table](../" + table + ")]", extra, "# [HTTP](#tab/http)", "```msgraph-interactive",
      "GET " + (topic === "Files" ? "" : "https://graph.microsoft.com/v1.0") + http, "```",
      "# [C#](#tab/csharp)", "[!INCLUDE [sample-code](../" + samplePath + ")]",
    ].join("\n"));
    files.set(samplePath, "```csharp\n" + statement + "\n```");
  }
  add("drives.GetRoot", "Files", "/drives/{drive-id}/root", "driveitem-get", "Files.Read", "get-drive-root", "/me/drive/root",
    'var result = await graphClient.Drives["{drive-id}"].Root.GetAsync();',
    "abab9cfe1aab18d5435e3503fbc6c1db47961cc2f6652ee330810b22402537a2", "root folder of the user's OneDrive.");
  add("me.teamwork.ListAssociatedTeams", "Teams", "/me/teamwork/associatedTeams", "associatedteaminfo-list",
    "Team.ReadBasic.All", "list-associatedteaminfo", "/me/teamwork/associatedTeams",
    "var result = await graphClient.Me.Teamwork.AssociatedTeams.GetAsync();",
    "be5ff91a341ef6b57f81897f73062934803b81e2328edb7111a08cf4dde24829",
    "with user delegated permissions, this operation only works for the `me` user.");
  add("me.chats.ListMembers", "Teams", "/me/chats/{chat-id}/members", "chat-list-members", "Chat.ReadBasic",
    "list-conversation-members-1", "/me/chats/example/members", 'var result = await graphClient.Me.Chats["{chat-id}"].Members.GetAsync();',
    "7db812481ee93bba899ff00c0cda7f3b510bed0709767e8f11395fd45a1395e2");
  add("chats.messages.GetHostedContentsContent", "Teams",
    "/chats/{chat-id}/messages/{chatMessage-id}/hostedContents/{chatMessageHostedContent-id}/$value",
    "chatmessagehostedcontent-get", "Chat.Read", "get-hostedcontentchatmessage-2", "/chats/a/messages/b/hostedContents/c/$value",
    'await graphClient.Chats["{chat-id}"].Messages["{chatMessage-id}"].HostedContents["{chatMessageHostedContent-id}"].Content.GetAsync();',
    "35bd700c781f7adaa4ca970412278ac3b8c7550629610c716a5e8df8d53d5b2e");
  const swap = "/teams/{teamId}/schedule/swapShiftsChangeRequests/{swapShiftsChangeRequestId}";
  add("teams.schedule.GetSwapShiftsChangeRequests", "Teams", "/teams/{team-id}/schedule/swapShiftsChangeRequests/{swapShiftsChangeRequest-id}",
    "swapshiftschangerequest-get", "Schedule.Read.All", "get-swapshiftschangerequest-1", swap,
    'var result = await graphClient.Teams["{team-id}"].Schedule.SwapShiftsChangeRequests["{swapShiftsChangeRequest-id}"].GetAsync();',
    "5d827dd199a8f84f480d8c6ec8a71046ed2e0ec8cff6f80ee8818acebb18a2f7");
  add("groups.members.GetCount-e1e6", "Cross-workload review", "/groups/{group-id}/members/$count", "group-list-members",
    "GroupMember.ReadBasic.All", "get-count-only", "/groups/ab-cd/members/$count\nConsistencyLevel: eventual",
    'await graphClient.Groups["{group-id}"].Members.Count.GetAsync((requestConfiguration) =>\n' +
    '{\n\trequestConfiguration.Headers.Add("ConsistencyLevel", "eventual");\n});',
    "6e8852e0b42c04310daf52081862a298b2c2cb7f8ddf2300d74228dedb522fec");
  const run = (patch: Partial<Evidence> = {}) => sdkReadEvidence("v1.0", (version, path) => {
    assert.equal(version, "v1.0");
    return files.get(path) ?? "";
  }, { sources, groupSchemas, pageScopes, ...patch });
  return { run, files, sources };
}

test("exact SDK GETs preserve original sources, own-drive and count conditions and the chat-only scope", () => {
  const { run, sources } = fixture();
  const links = run();
  assert.equal(links.length, 6);
  assert.equal(sdkReadSamples("beta").length, 5);
  assert.equal(links.find(l => l.source.topic === "Files")?.drive, "/me/drive");
  assert.deepEqual(links.find(l => l.source.path.endsWith("/$value"))?.scopes, ["Chat.Read"]);
  assert.equal(links.find(l => l.source.path.endsWith("/$count"))?.consistencyLevel, "eventual");
  assert(sources.every(s => !s.scopes.length));
  assert.throws(() => run({ groupSchemas: new Map() }), /SDK read contract/);
  assert.throws(() => run({ unsupported: new Set(["v1.0:api/driveitem-get.md"]) }), /SDK permission/);
});

test("missing include, unrelated SDK call, permission swap, header change and paired selector drift all fail", () => {
  for (const [key, from, to] of [
    ["api/driveitem-get.md", "sample-code", "unlinked"],
    ["api/driveitem-get.md", "/me/drive/root", "/users/{user-id}/drive/root"],
    ["api/chat-list-members.md", "/v1.0/", "/beta/"],
    ["api/chatmessagehostedcontent-get.md", "Permissions for chat", "Permissions for channel"],
    ["api/chatmessagehostedcontent-get.md", "/$value", ""],
    ["api/group-list-members.md", "ConsistencyLevel: eventual", ""],
    ["includes/permissions/driveitem-get-permissions.md", "Files.Read", "Files.Read.All"],
    ["includes/snippets/csharp/get-drive-root-csharp-snippets.md", ".Root", ".Items"],
    ["includes/snippets/csharp/get-drive-root-csharp-snippets.md", "```csharp", "```text"],
    ["includes/snippets/csharp/get-count-only-csharp-snippets.md", "eventual", "other"],
  ] as const) {
    const { files, run } = fixture();
    const original = files.get(key);
    assert(original && original.includes(from));
    files.set(key, original.replace(from, to));
    assert.throws(() => run(), key);
  }
});
