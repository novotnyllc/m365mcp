import assert from "node:assert/strict";
import test from "node:test";
import { reference } from "./docs.ts";

const none = new Map<string, string>();
const fence = "```";
const block = (language: string, ...lines: string[]) => [fence + language, ...lines, fence].join("\n");
const requests = (page: string, version?: string) => [...reference(page, none, version).requests].sort();

test("request blocks under the request heading are read whatever their label", () => {
  const page = [
    "## HTTP Request",
    "<!-- { \"blockType\": \"ignored\" } -->",
    block("msgraph-interactive", "GET /me/drive/items/{id}/workbook/worksheets/{id|name}/charts/{name}/image(width=640)"),
    block("", "DELETE /financials/companies/{id}/items/{id}"),
    block(" http", "get sites/{site-id}/termStore/sets/{set-id}?$select=id"),
    "## Request headers",
    block("", "PATCH /me/ignored"),
    block("json", "POST /me/ignored"),
    "## Examples",
    block("msgraph-interactive", "GET /sites/7f50f45e/pages"),
    block("http", "GET /me/sample"),
  ].join("\n");
  const parsed = reference(page, none);
  assert.deepEqual([...parsed.requests].sort(), [
    "DELETE /financials/companies/{}/items/{}",
    "GET /me/drive/items/{}/workbook/worksheets/{}/charts/{}/image(width=640)",
    "GET /sites/{}/termStore/sets/{}",
  ]);
  assert.deepEqual([...parsed.examples], ["GET /me/sample"]);
});

test("documented notation is never rewritten into another route", () => {
  const page = "## HTTP request\n" + block("http",
    "GET /me/mailFolders/",
    "GET /applications/delta",
    "GET /users/microsoft.graph.AgentUser",
    "GET /me/drive/root:/{item-path}:/workbook",
    "POST ** Collection URI for microsoft.graph.example not found",
    "GET https:security/collaboration/analyzedEmails",
    "GET requests are throttled",
    "GET example",
    "FETCH /me",
    "HTTP/1.1 200 OK",
  );
  assert.deepEqual(requests(page), [
    "GET /applications/delta",
    "GET /me/drive/root:/{}:/workbook",
    "GET /me/mailFolders/",
    "GET /users/microsoft.graph.AgentUser",
  ]);
});

test("absolute URLs count only for the same version under the request heading", () => {
  const page = [
    "## HTTP request",
    block("http",
      "GET https://graph.microsoft.com/v1.0/me/todo/lists/{id}/tasks?$top=2",
      "GET https://graph.microsoft.com/beta/me/chats",
      "GET https://graph.microsoft.us/v1.0/me/events",
      "GET https://example.com/v1.0/me/contacts"),
    "## Optional query parameters",
    block("http", "GET https://graph.microsoft.com/v1.0/groups?$orderby=displayName"),
    "## Example",
    "# [HTTP](#tab/http)",
    "### HTTP request",
    block("http", "GET https://graph.microsoft.com/v1.0/me/messages/AAMk"),
    "## Get a single thumbnail",
    "### HTTP request",
    block("http", "GET https://graph.microsoft.com/v1.0/me/drive/items/{id}/thumbnails"),
  ].join("\n");
  assert.deepEqual(requests(page), []);
  assert.deepEqual(requests(page, "v1.0"), ["GET /me/drive/items/{}/thumbnails", "GET /me/todo/lists/{}/tasks"]);
  assert.deepEqual(requests(page, "beta"), ["GET /me/chats"]);
  assert.deepEqual([...reference(page, none, "v1.0").examples], []);
});

test("scope evidence is whole names from delegated work rows only", () => {
  const includes = new Map([["case-permissions.md", [
    "|Permission type|Least privileged permissions|Higher privileged permissions|",
    "|:---|:---|:---|",
    "|Delegated (work or school account)|eDiscovery.Read.All|eDiscovery.ReadWrite.All|",
    "|Delegated (personal Microsoft account)|Files.Read|Not available.|",
    "|Application|Sites.Read.All|Not supported.|",
  ].join("\n")]]);
  const page = [
    "[!INCLUDE [permissions-table](../includes/permissions/case-permissions.md)]",
    "[!INCLUDE [permissions-table](../includes/permissions/absent-permissions.md)]",
    "|Delegated (work or school account) | TeamsAppInstallation.ReadWriteForTeam<sup>1</sup>, `Group.ReadWrite.All`<br/>For **chat**: Chat.Read. See e.g. microsoft.graph.chat |",
    "| Supported resource | Delegated (work or school account) | Application |",
    "|:---|:---|:---|",
    "| group calendar | Group.Read.All | Calendars.Read |",
  ].join("\n");
  assert.deepEqual(reference(page, includes).scopes, [
    "Chat.Read", "Group.ReadWrite.All", "TeamsAppInstallation.ReadWriteForTeam",
    "eDiscovery.Read.All", "eDiscovery.ReadWrite.All",
  ]);
  assert.deepEqual(reference("|Delegated (work or school account)|Not supported.|Not supported.|", includes).scopes, []);
});
