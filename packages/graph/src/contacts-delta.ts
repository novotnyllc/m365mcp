import { createHmac } from "node:crypto";
import type { ReadSpec } from "./contracts.ts";
import { GraphError, id, object } from "./mail.ts";
import { identifiers } from "./projection.ts";

const contactFolder = "/contactFolders/{contactFolder-id}/contacts/delta";
const text = { nullable: "string" } as const;
const info = { marker: "string", removed: "boolean", displayName: text } as const;
const base = {
  method: "GET", effect: "read", revision: "1", scope: "Contacts.Read", version: "v1.0", topic: "people.contacts",
  paging: "page", pagingKey: "$skiptoken", skipTop: true, outlookDelta: "contacts",
} as const;
const routes = [
  { op: "people.contacts.folderChanges", target: "me", path: "/me/contactFolders/delta" },
  { op: "people.contacts.changes", target: "me", path: "/me" + contactFolder },
  { op: "people.personal.folderChanges", target: "users", path: "/users/{user-id}/contactFolders/delta", ownPeople: true },
  { op: "people.personal.changes", target: "users", path: "/users/{user-id}" + contactFolder, ownPeople: true },
] as const;

const specs = routes.map(route => {
  const contacts = route.path.endsWith(contactFolder);
  const documentation = contacts ? "contact-delta" : "contactfolder-delta";
  const operationId = "v1.0:api/" + documentation + ".md#GET " + route.path.replace(/\{[\w-]+\}/g, "{}");
  const wire = { ...base, ...route, documentation, operationId };
  return contacts ? {
    ...wire, args: { folderId: "id" }, ids: { "contactFolder-id": "folderId" },
    consumes: { folderId: { kind: "people.folder", from: ["people.contacts.folders"] } },
    fields: { ...info, companyName: text },
  } as const : { ...wire, fields: { ...info, parentMarker: text } } as const;
});

export function contactsDeltaSpecs() { return structuredClone(specs); }

export function validateContactsDelta(spec: ReadSpec): void {
  const { label: _label, example: _example, terms: _terms, description: _description, source: _source, ...wire } = spec;
  const expected = specs.find(entry => entry.op === spec.op);
  if (!expected || Object.keys(wire).length !== Object.keys(expected).length ||
      !Object.entries(expected).every(([key, value]) => JSON.stringify(Reflect.get(wire, key)) === JSON.stringify(value))) {
    throw new Error("Invalid contact delta contract");
  }
}

export function contactsDeltaSelect(op: string): string[] {
  const route = routes.find(entry => entry.op === op);
  if (!route) throw new Error("Invalid contact delta operation");
  return ["id", "parentFolderId", "displayName", ...(route.path.endsWith(contactFolder) ? ["companyName"] : [])];
}

// Both Outlook delta examples lowercase this one segment on continuation.
// Folder IDs remain byte-for-byte unchanged.
export function contactDeltaPath(path: string): string {
  return path.replace(/^(\/v1\.0\/(?:me|users\/[\da-fA-F-]{36}))\/contactFolders(?=\/(?:[\w-]{1,512}(?:%3D|=){0,2}\/contacts\/)?delta$)/,
    "$1/contactfolders");
}

function verify(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("provider_error");
}

export function contactsDeltaRow(op: string, row: unknown, args: Record<string, unknown>, series: string): unknown {
  const route = routes.find(entry => entry.op === op);
  verify(route && identifiers.guid.safeParse(series).success && object(row) && typeof row.id === "string" && id.test(row.id));
  const contacts = route.path.endsWith(contactFolder);
  const type = contacts ? "contact" : "contactFolder";
  verify(row["@odata.type"] === undefined || row["@odata.type"] === "#microsoft.graph." + type ||
    row["@odata.type"] === "microsoft.graph." + type);
  if (contacts) verify(typeof args.folderId === "string" && id.test(args.folderId));
  // Correlation ends with the cursor series. No marker is a resource selector.
  const marker = (value: string) => "change_" + createHmac("sha256", series)
    .update(JSON.stringify([op, args.folderId, value])).digest("base64url");
  const removed = Object.hasOwn(row, "@removed");
  const info = { marker: marker(row.id), removed };
  if (removed) {
    const reason = row["@removed"];
    verify(object(reason) && Object.keys(reason).length === 1 && reason.reason === "deleted" &&
      Object.keys(row).every(key => ["id", "@odata.type", "@removed"].includes(key)));
    return { ...info, displayName: null, ...(contacts ? { companyName: null } : { parentMarker: null }) };
  }
  verify(typeof row.parentFolderId === "string" && id.test(row.parentFolderId) && row.parentFolderId !== row.id);
  if (contacts) {
    verify(row.parentFolderId === args.folderId);
    return { ...info, displayName: row.displayName, companyName: row.companyName };
  }
  verify(typeof row.displayName === "string");
  return { ...info, displayName: row.displayName, parentMarker: marker(row.parentFolderId) };
}
