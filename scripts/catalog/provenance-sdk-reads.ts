import assert from "node:assert/strict";
import { assertSdkCall } from "./sdk-call.ts";
import type { Evidence } from "./families.ts";

type Version = "v1.0" | "beta";
type ReadFile = (version: Version, path: string) => string;

function pins(version: Version) {
  return [
    {
      topic: "Files", operation: "drives.GetRoot", path: "/drives/{drive-id}/root",
      slug: "driveitem-get", scope: "Files.Read", sample: version === "beta" ? "get-item-metadata" : "get-drive-root",
      call: 'Drives["{drive-id}"].Root', http: /^\/me\/drive\/root$/,
      shape: "abab9cfe1aab18d5435e3503fbc6c1db47961cc2f6652ee330810b22402537a2",
    },
    {
      topic: "Teams", operation: "me.teamwork.ListAssociatedTeams", path: "/me/teamwork/associatedTeams",
      slug: "associatedteaminfo-list", scope: "Team.ReadBasic.All", sample: "list-associatedteaminfo",
      call: "Me.Teamwork.AssociatedTeams", http: /^\/me\/teamwork\/associatedTeams$/,
      shape: "be5ff91a341ef6b57f81897f73062934803b81e2328edb7111a08cf4dde24829",
    },
    {
      topic: "Teams", operation: "me.chats.ListMembers", path: "/me/chats/{chat-id}/members", slug: "chat-list-members",
      scope: "Chat.ReadBasic", sample: version === "beta" ? "list-conversation-members" : "list-conversation-members-1",
      call: 'Me.Chats["{chat-id}"].Members', http: /^\/me\/chats\/[^/?\s]+\/members$/,
      shape: "7db812481ee93bba899ff00c0cda7f3b510bed0709767e8f11395fd45a1395e2",
    },
    {
      topic: "Teams", operation: "chats.messages.GetHostedContentsContent",
      path: "/chats/{chat-id}/messages/{chatMessage-id}/hostedContents/{chatMessageHostedContent-id}/$value",
      slug: "chatmessagehostedcontent-get", scope: "Chat.Read", sample: "get-hostedcontentchatmessage-2",
      call: 'Chats["{chat-id}"].Messages["{chatMessage-id}"].HostedContents["{chatMessageHostedContent-id}"].Content',
      http: /^\/chats\/[^/?\s]+\/messages\/[^/?\s]+\/hostedContents\/[^/?\s]+\/\$value$/,
      shape: "35bd700c781f7adaa4ca970412278ac3b8c7550629610c716a5e8df8d53d5b2e",
    },
    {
      topic: "Teams", operation: "teams.schedule.GetSwapShiftsChangeRequests",
      path: "/teams/{team-id}/schedule/swapShiftsChangeRequests/{swapShiftsChangeRequest-id}",
      slug: "swapshiftschangerequest-get", scope: "Schedule.Read.All", sample: "get-swapshiftschangerequest-1",
      call: 'Teams["{team-id}"].Schedule.SwapShiftsChangeRequests["{swapShiftsChangeRequest-id}"]',
      http: /^\/teams\/\{teamId\}\/schedule\/swapShiftsChangeRequests\/\{swapShiftsChangeRequestId\}$/,
      shape: "5d827dd199a8f84f480d8c6ec8a71046ed2e0ec8cff6f80ee8818acebb18a2f7",
    },
    ...(version === "beta" ? [] : [{
      topic: "Cross-workload review", operation: "groups.members.GetCount-e1e6", path: "/groups/{group-id}/members/$count",
      slug: "group-list-members", scope: "GroupMember.ReadBasic.All", sample: "get-count-only",
      call: 'Groups["{group-id}"].Members.Count', http: /^\/groups\/[\da-f-]+\/members\/\$count$/,
      shape: "6e8852e0b42c04310daf52081862a298b2c2cb7f8ddf2300d74228dedb522fec",
    }]),
  ];
}

const samplePath = (name: string) => "includes/snippets/csharp/" + name + "-csharp-snippets.md";
export const sdkReadSamples = (version: Version) => pins(version).map(pin => samplePath(pin.sample));

// Verify the HTTP tab paired with this exact call. The signed-in drive
// example supplies no evidence for a different user's drive or a library.
function example(version: Version, pin: ReturnType<typeof pins>[number], page: string, sample: string, code: string) {
  const count = pin.path.endsWith("/$count");
  const result = count || pin.path.endsWith("/$value") ? "" : "var result = ";
  const statement = result + "await graphClient." + pin.call + ".GetAsync(" + (count ? "(requestConfiguration) =>" : ");");
  assertSdkCall(page, sample, code, statement);
  const tail = count ? '\n{\n\trequestConfiguration.Headers.Add("ConsistencyLevel", "eventual");\n});' : "";
  const blocks = code.split("```csharp\n");
  const body = blocks[1]?.split("```");
  assert(blocks.length === 2 && body?.length === 2 && body[0]?.split("\n")
    .filter(line => line.trim() && !line.startsWith("//")).join("\n") === statement + tail, "changed SDK arguments");

  const tabs = page.split("# [C#](#tab/csharp)\n[!INCLUDE [sample-code](../" + sample + ")]");
  const http = tabs[0]?.split("# [HTTP](#tab/http)\n");
  const tab = http && http.length > 1 && http.at(-1);
  assert(tab, "missing HTTP tab " + pin.slug);
  const request = /```(?:msgraph-interactive| http)\nGET ([^\n]+)\n([^`]*)```\s*$/.exec(tab);
  assert(tabs.length === 2 && request?.[1], "missing paired HTTP request " + pin.slug);
  const prefix = pin.operation === "drives.GetRoot" ? "" : "https://graph.microsoft.com/" + version;
  assert(request[1].startsWith(prefix) && pin.http.test(request[1].slice(prefix.length)), "different HTTP selector " + pin.slug);
  assert.equal(request[2]?.trim(), count ? "ConsistencyLevel: eventual" : "", "unexpected HTTP headers or body");
}

export function sdkReadEvidence(version: Version, file: ReadFile, input: Evidence) {
  const byId = new Map(input.sources.map(row => [row.id, row]));
  return pins(version).map(pin => {
    const source = byId.get(version + ":" + pin.operation);
    const key = version + ":api/" + pin.slug + ".md";
    assert(source?.kind === "operation" && source.version === version && source.operationId === pin.operation &&
      source.topic === pin.topic && source.method === "GET" && !source.body && source.path === pin.path &&
      !source.documentation.length && !source.scopes.length && input.groupSchemas?.get(source.id) === pin.shape,
      "review SDK read contract " + pin.operation);
    const page = file(version, "api/" + pin.slug + ".md");
    const sample = samplePath(pin.sample);
    example(version, pin, page, sample, file(version, sample));

    assert(!input.unsupported?.has(key) && input.pageScopes.get(key)?.includes(pin.scope), "review SDK permission " + key);
    if (pin.path.endsWith("/$value")) {
      // The same reference covers channel content and chat replies with different permissions.
      const chat = page.split("### Permissions for chat\n")[1]?.split(/^##/m)[0];
      assert(chat?.includes("|Delegated (work or school account)| Chat.Read, Chat.ReadWrite|"), "review hosted chat scope");
    } else {
      const table = "includes/permissions/" + pin.slug + "-permissions.md";
      assert(page.includes("[!INCLUDE [permissions-table](../" + table + ")]") &&
        file(version, table).includes("|Delegated (work or school account)|" + pin.scope + "|"), "review SDK delegated row " + key);
    }
    if (pin.operation === "me.teamwork.ListAssociatedTeams") {
      assert(page.includes("with user delegated permissions, this operation only works for the `me` user."));
    }
    const ownDrive = pin.operation === "drives.GetRoot";
    if (ownDrive) assert(page.includes("root folder of the user's OneDrive."));
    const count = pin.path.endsWith("/$count");
    if (count) assert(source.parameters.includes("ConsistencyLevel"));
    const scopes = [pin.scope];
    return { page: key + "#" + source.id, sample: version + ":" + sample, scopes,
      ...(ownDrive && { drive: "/me/drive" }), ...(count && { consistencyLevel: "eventual" }),
      source: { ...source, documentation: [pin.slug], scopes } };
  });
}
