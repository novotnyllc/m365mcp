import { createHmac } from "node:crypto";
import type { ReadSpec } from "./contracts.ts";
import { GraphError, id, object } from "./mail.ts";
import { identifiers } from "./projection.ts";

const info = { marker: "string", removed: "boolean" } as const;
const text = { nullable: "string" } as const;
const flag = { nullable: "boolean" } as const;
const common = {
  method: "GET", target: "me", scope: "Mail.ReadBasic", effect: "read", version: "v1.0", revision: "1",
  paging: "page", pagingKey: "$skiptoken", mailDelta: true,
} as const;

const specs = [
  { ...common, op: "mail.folders.delta", path: "/me/mailFolders/delta", topic: "mail.folders", skipTop: true,
    operationId: "v1.0:api/mailfolder-delta.md#GET /me/mailFolders/delta", documentation: "mailfolder-delta",
    fields: { ...info, displayName: text, parentMarker: text } },
  { ...common, op: "mail.messages.delta", path: "/me/mailFolders/{mailFolder-id}/messages/delta", topic: "mail.messages",
    operationId: "v1.0:api/message-delta.md#GET /me/mailFolders/{}/messages/delta", documentation: "message-delta",
    args: { folderId: "id" }, ids: { "mailFolder-id": "folderId" },
    consumes: { folderId: { kind: "mail.folder", from: ["mail.folders.get"] } },
    fields: { ...info, subject: text, isRead: flag, isDraft: flag } },
  { ...common, op: "mail.notes.delta", path: "/me/notes/delta", topic: "mail.notes", scope: "ShortNotes.Read",
    operationId: "v1.0:api/note-delta.md#GET /me/notes/delta", documentation: "note-delta",
    fields: { ...info, subject: text, lastModifiedDateTime: text } },
] as const;

export function mailDeltaSpecs() { return structuredClone(specs); }

export function validateMailDelta(spec: ReadSpec): void {
  const { label: _label, example: _example, terms: _terms, description: _description, source: _source, ...wire } = spec;
  const expected = specs.find(candidate => candidate.op === spec.op);
  if (!expected || Object.keys(wire).length !== Object.keys(expected).length ||
      !Object.entries(expected).every(([name, value]) => JSON.stringify(Reflect.get(wire, name)) === JSON.stringify(value))) {
    throw new Error("Invalid mail delta contract");
  }
}

export function mailDeltaSelect(op: string): readonly string[] {
  switch (op) {
    case "mail.folders.delta": return ["id", "displayName", "parentFolderId"];
    case "mail.messages.delta": return ["id", "parentFolderId", "subject", "isRead", "isDraft"];
    case "mail.notes.delta": return ["id", "subject", "lastModifiedDateTime"];
    default: throw new Error("Invalid mail delta operation");
  }
}

function verify(ok: unknown): asserts ok {
  if (!ok) throw new GraphError("provider_error");
}

// The marker correlates removals and updates only within the short-lived
// cursor chain. It cannot be opened as a resource reference or path selector.
export function mailDeltaRow(op: string, row: unknown, args: Record<string, unknown>, series: string): unknown {
  verify(identifiers.guid.safeParse(series).success && object(row) && typeof row.id === "string" && id.test(row.id));
  if (Object.hasOwn(row, "@odata.type")) {
    const type = row["@odata.type"];
    const expected = op === "mail.folders.delta" ? ["mailFolder", "mailSearchFolder"] :
      op === "mail.notes.delta" ? ["note"] :
      ["message", "eventMessage", "eventMessageRequest", "eventMessageResponse", "eventMessageCancellation"];
    verify(typeof type === "string" && expected.some(name =>
      type === "#microsoft.graph." + name || type === "microsoft.graph." + name));
  }
  const marker = (value: string) => "change_" + createHmac("sha256", series)
    .update(JSON.stringify([op, args.folderId, value])).digest("base64url");
  const removed = Object.hasOwn(row, "@removed");
  if (removed) {
    const deletion = row["@removed"];
    verify(object(deletion) && Object.keys(deletion).length === 1 && deletion.reason === "deleted" &&
      Object.keys(row).every(key => ["id", "@odata.type", "@removed"].includes(key)));
  }
  const result = { marker: marker(row.id), removed };
  switch (op) {
    case "mail.folders.delta": {
      if (removed) return { ...result, displayName: null, parentMarker: null };
      verify(typeof row.displayName === "string" && typeof row.parentFolderId === "string" &&
        id.test(row.parentFolderId) && row.parentFolderId !== row.id);
      return { ...result, displayName: row.displayName, parentMarker: marker(row.parentFolderId) };
    }
    case "mail.messages.delta": {
      verify(typeof args.folderId === "string" && id.test(args.folderId));
      // A moved message may be reported as removed from this folder. Do not
      // infer deletion from the mailbox or guess a new parent for it.
      if (removed) return { ...result, subject: null, isRead: null, isDraft: null };
      verify(row.parentFolderId === args.folderId && typeof row.isRead === "boolean" && typeof row.isDraft === "boolean");
      return { ...result, subject: row.subject, isRead: row.isRead, isDraft: row.isDraft };
    }
    case "mail.notes.delta": {
      if (removed) return { ...result, subject: null, lastModifiedDateTime: null };
      return { ...result, subject: row.subject, lastModifiedDateTime: row.lastModifiedDateTime };
    }
    default: throw new GraphError("unavailable");
  }
}

// The initial projection and page size are encoded in the provider's token.
// Keep the original wire URL, accepting only the documented token for this phase.
type Failure = "invalid_cursor" | "provider_error";
function link(value: unknown, first: URL, code: Failure, key: "skiptoken" | "deltatoken") {
  const path = first.pathname;
  if (first.origin !== "https://graph.microsoft.com" ||
      !/^\/v1\.0\/me\/(?:notes|mailFolders(?:\/[\w-]{1,512}(?:%3D){0,2}\/messages)?)\/delta$/.test(path) ||
      typeof value !== "string" || value.length > 8192 || /[^!-~]/.test(value)) throw new GraphError(code);
  const parts = value.split("?");
  if (parts.length !== 2 || parts[0]?.replace(/%3d/gi, "=") !== first.origin + path.replace(/%3D/g, "=")) {
    throw new GraphError(code);
  }
  const token = /^(?:\$|%24)(skiptoken|deltatoken)=((?:[a-zA-Z0-9._~+/-]|%2[BbFf])+(?:=|%3[Dd]){0,2})$/.exec(parts[1]!);
  if (token?.[1] !== key) throw new GraphError(code);
  return value;
}

export function mailDeltaLink(value: unknown, first: URL, code: Failure) {
  return link(value, first, code, "deltatoken");
}
export function mailNextLink(value: unknown, first: URL, code: Failure) {
  return link(value, first, code, "skiptoken");
}
