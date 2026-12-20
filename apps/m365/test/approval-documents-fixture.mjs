import { oid, tid } from "@m365mcp/broker/test/flow.mjs";
import { createDocument, documentMime } from "@m365mcp/graph/src/documents.ts";
import { reads, officeReads, driveRootGet, rootByName } from "@m365mcp/graph/src/reads/files.ts";
import { approvedChange } from "../src/approval-registrations.ts";
import { setup } from "./effect-fixture.mjs";

export const driveId = "b!drive";
export const metadata = { sharepointIds: { tenantId: tid, siteId: "00000000-0000-0000-0000-000000000002",
  webId: "00000000-0000-0000-0000-000000000003", listId: "00000000-0000-0000-0000-000000000004" },
  eTag: '"v1"' };

export async function rootFixture(t, change, byName = false) {
  const { op } = change.operation;
  const format = op.split(".")[1];
  const create = op.endsWith(".createInRoot");
  const mime = format === "text" ? "text/plain" : documentMime[format];
  const name = "Proposal." + (format === "text" ? "txt" : format);
  const producer = create ? "files.drive.root.get" : "files.drive.root.children.list";
  const ops = ["files.drives.list", byName ? rootByName.right.id : "files.drive.root.children.list", ...change.requiresRights];
  const producers = [...reads, ...officeReads, driveRootGet, rootByName].filter(read => ops.includes(read.right.id));
  const selected = approvedChange(change);
  const state = setup(t, producers, [selected]);
  const { f, connect } = state;
  const account = await connect([...ops, op]);
  const root = { id: "root-opaque", root: {}, folder: {}, parentReference: { driveId }, sharepointIds: metadata.sharepointIds };
  const actor = { user: { id: oid } };
  const original = format === "xlsx" ? new Uint8Array() : format === "text" ? new TextEncoder().encode("Draft note") : createDocument(format, "Draft note");
  let bytes = original;
  const item = { ...metadata, name, id: "item-opaque", size: bytes.length, file: { mimeType: mime }, cTag: "before",
    createdBy: actor, lastModifiedBy: actor, parentReference: { id: root.id, driveId,
      path: "/drives/b!drive/root:", siteId: metadata.sharepointIds.siteId } };
  f.graph = async request => {
    const { pathname } = new URL(request.url);
    if (pathname === "/v1.0/me/drives") return Response.json({ value: [{ id: driveId, driveType: "business", name: "Work", owner: actor }] });
    if (pathname === "/v1.0/me/drive/root") return Response.json(root);
    if (pathname.endsWith("/root/children")) return Response.json({ value: [item] });
    if (request.method === "PUT") {
      bytes = new Uint8Array(await request.arrayBuffer());
      Object.assign(item, { size: bytes.length, cTag: "after", eTag: '"saved"' });
      return Response.json({ ...item, sharepointIds: undefined }, { status: create ? 201 : 200 });
    }
    if (pathname.endsWith("/contentStream")) return new Response(bytes, {
      status: format === "text" ? 206 : 200,
      headers: { "Content-Type": mime, ...(format === "text" && { "Content-Range": "bytes 0-" + (bytes.length - 1) + "/" + bytes.length }) },
    });
    return Response.json(item);
  };
  const drive = (await account.read("files.drives.list")).items[0].id;
  const parent = (await account.read(byName ? driveRootGet.right.id : producer, { driveId: drive })).items[0].id;
  const ref = byName && !create ?
    (await account.read(rootByName.right.id, { driveId: drive, driveItemId: parent, name })).items[0].id : parent;
  const request = { op, args: { driveId: drive, driveItemId: ref,
    ...(format === "xlsx" ? { name, rows: [["7", 7], ["<Title>", -4]] } : create ? { name, text: "Final note" } : { find: "Draft", replacement: "Final" }) } };
  return { ...state, selected, account, request, name, item, create };
}
