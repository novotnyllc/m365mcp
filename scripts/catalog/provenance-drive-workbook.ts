import { assertSdkCall } from "./sdk-call.ts";
import assert from "node:assert/strict";
import type { Evidence } from "./families.ts";

const base = "/drives/{drive-id}/items/{driveItem-id}/workbook/";
const entity = "drives.items.workbook.";
const action = "drives.drive.items.driveItem.workbook.";
const sheet = "worksheets/{workbookWorksheet-id}";
const sheetCall = 'Worksheets["{workbookWorksheet-id}"]';
const pins = [
  ["workbook-list-worksheets", "get-worksheets", "worksheets", entity + "ListWorksheets", "Worksheets.GetAsync();"],
  ["worksheet-get", "get-worksheet", sheet, entity + "GetWorksheets", sheetCall + ".GetAsync();"],
  ["worksheet-range", "worksheet-range", sheet + "/range(address='{address}')",
    action + "worksheets.workbookWorksheet.range-b0fa", sheetCall + '.RangeWithAddress("{address}").GetAsync();'],
  ["table-list", "get-tablecollection", "tables", entity + "ListTables", "Tables.GetAsync();"],
  ["table-get", "get-table", "tables/{workbookTable-id}", entity + "GetTables", 'Tables["{workbookTable-id}"].GetAsync();'],
  ["workbook-createsession", "create-workbook-session", "createSession", action + "createSession", "CreateSession.PostAsync(requestBody);"],
  ["workbook-closesession", "close-workbook-session", "closeSession", action + "closeSession",
    "CloseSession.PostAsync(requestBody, (requestConfiguration) =>"],
] as const;
const snippet = (name: string) => "includes/snippets/csharp/" + name + "-csharp-snippets.md";
const sessions = [
  "create-excel-session", "close-excel-session",
] as const;
export const betaSessionSamples = sessions.map(snippet);
export const driveSamples = pins.map(([, sample]) => snippet(sample));

// The HTTP examples use /me. Only a linked SDK example on that very page
// which actually calls the named /drives operation proves its second selector.
// Session persistence and the empty close body come from the normative text.
export function driveWorkbookEvidence(file: (relative: string) => string, { sources, pageScopes }: Evidence, version: "v1.0" | "beta" = "v1.0") {
  const overview = file("excel.md");
  assert(overview.includes(version === "beta" ? "OneDrive, SharePoint" : "OneDrive for Business") &&
    overview.includes("When the value of `persistChanges` is set to `false`, a nonpersistent session id is returned."));
  const reviewed = version === "beta" ? pins.filter(([, , tail]) => tail.endsWith("Session")) : pins;
  return reviewed.map(([slug, name, tail, operationId, call], i) => {
    const page = version + ":api/" + slug + ".md";
    const body = file("../api/" + slug + ".md");
    const sample = version === "beta" ? betaSessionSamples[i] : snippet(name);
    assert(sample);
    const source = sources.find(s => s.id === version + ":" + operationId);
    const method = tail.endsWith("Session") ? "POST" : "GET";
    assert(source?.kind === "operation" && source.operationId === operationId && source.version === version &&
      source.topic === "Excel" && source.path === base + tail && source.method === method &&
      source.body === (tail === "createSession") && !source.documentation.length && !source.scopes.length,
    "drive workbook source drift " + operationId);
    assert.deepEqual(pageScopes.get(page), ["Files.ReadWrite"], "delegated scope drift " + page);
    if (tail === "closeSession") assert(body.includes("This API doesn't require any request body."));
    if (tail === "createSession") assert(body.includes("Non-persistent session"));
    const prefix = tail === "closeSession" ? "await " : "var result = await ";
    const statement = prefix + 'graphClient.Drives["{drive-id}"].Items["{driveItem-id}"].Workbook.' + call;
    const code = file("../" + sample);
    assertSdkCall(body, sample, code, statement);
    if (version === "beta" && tail === "closeSession") {
      assert(code.includes('requestConfiguration.Headers.Add("workbook-session-id", "{session-id}");'));
    }
    const scopes = ["Files.ReadWrite"];
    return { page: page + "#" + source.id, sample: version + ":" + sample, scopes,
      source: { ...source, documentation: [slug], scopes } };
  });
}
