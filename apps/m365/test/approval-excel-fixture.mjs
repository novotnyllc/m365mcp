import { oid, tid } from "@m365mcp/broker/test/flow.mjs";
import { changes } from "@m365mcp/graph/src/changes/excel.ts";
import { exampleDriveId as drive } from "@m365mcp/graph/src/drive-example.ts";
import { documentMime } from "@m365mcp/graph/src/documents.ts";
import { listWorksheets } from "@m365mcp/graph/src/reads/excel.ts";
import { listDrives, rootChildren } from "@m365mcp/graph/src/reads/files.ts";
import { approvedChange } from "../src/approval-registrations.ts";
import { setup } from "./effect-fixture.mjs";

const [change] = changes;
const readers = [listDrives, rootChildren, listWorksheets];

export async function excelFixture(t, add = false) {
  const selected = approvedChange(add ? changes[1] : change);
  const needed = add ? [listDrives, rootChildren] : readers;
  const state = setup(t, needed, [selected]);
  const { f, connect } = state;
  const account = await connect([...needed.map(r => r.right.id), selected.change.right.id]);
  const item = { id: "01BOOK", name: "Budget.xlsx", createdBy: { user: { id: oid } }, lastModifiedBy: { user: { id: oid } }, size: 128, file: { mimeType: documentMime.xlsx },
    parentReference: { driveId: drive, id: "01ROOT", path: "/drive/root:" }, eTag: '"internal-version"', cTag: '"c1"',
    sharepointIds: { tenantId: tid, siteId: "00000000-0000-0000-0000-000000000002",
      webId: "00000000-0000-0000-0000-000000000003", listId: "00000000-0000-0000-0000-000000000004" } };
  const sheet = { id: "{FC034FA8-F8CC-4D24-9C0A-02A81B7792A0}", name: "Summary", visibility: "Visible" };
  f.graph = () => Response.json({ value: [{ id: drive, name: "Work", driveType: "business", owner: { user: { id: oid } } }] });
  const driveId = (await account.read(listDrives.right.id)).items[0].id;
  f.graph = () => Response.json({ value: [item] });
  const driveItemId = (await account.read(rootChildren.right.id, { driveId })).items[0].id;
  f.graph = request => {
    const path = new URL(request.url).pathname;
    if (path.endsWith("/createSession")) return Response.json({ id: "session", persistChanges: false }, { status: 201 });
    if (path.endsWith("/closeSession")) return new Response(null, { status: 204 });
    if (path.endsWith("/worksheets")) return Response.json({ value: [{ ...sheet, position: 0 }] });
    return Response.json(item);
  };
  if (add) return { ...state, selected, item, sheet, account,
    request: { op: selected.change.operation.op, args: { driveId, driveItemId, name: "Forecast" } } };
  const worksheetId = (await account.read(listWorksheets.right.id, { driveId, driveItemId })).items[0].id;
  const args = { driveId, driveItemId, worksheetId, address: "B7", content: "Please check these totals." };
  f.graph = request => {
    const path = new URL(request.url).pathname;
    if (request.method !== "GET") throw Error("lost response");
    if (path.includes("/range(")) return Response.json({ address: sheet.name + "!B7", rowCount: 1, columnCount: 1, cellCount: 1 });
    return Response.json(path.includes("/worksheets/") ? sheet : item);
  };
  return { ...state, selected, item, sheet, account, request: { op: selected.change.operation.op, args } };
}

export function saveWorksheet({ f, sheet, item }) {
  const added = { ...sheet, id: "{00000000-0000-4000-8000-000000000001}", name: "Forecast", position: 1 };
  const value = [{ ...sheet, position: 0 }];
  f.graph = wire => {
    if (wire.method === "POST") {
      value.push(added);
      return Response.json(added, { status: 201 });
    }
    return Response.json(new URL(wire.url).pathname.endsWith("/worksheets") ? { value } : item);
  };
}
