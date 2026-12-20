import assert from "node:assert/strict";
import type { Source } from "./families.ts";

export const copyId = "v1.0:me.messages.message.copy";
export const copyMessage = "v1.0:me.GetMessages";
export const copyFolder = "v1.0:me.GetMailFolders";

// These reads already have independent entries in the lock. Do not add
// another catalog row, grant or callable read for a copy check.
export function copyLookup(id: string, auxiliary: readonly Source[]) {
  assert(id === copyMessage || id === copyFolder, "unexpected copy lookup");
  const message = id === copyMessage;
  const rows = auxiliary.filter(row => row.id === id);
  const row = rows[0];
  assert(rows.length === 1 && row?.kind === "operation" && row.topic === "Mail" && row.version === "v1.0" &&
    row.method === "GET" && row.selector === "me" && !row.body && row.id === "v1.0:" + row.operationId &&
    row.path === (message ? "/me/messages/{message-id}" : "/me/mailFolders/{mailFolder-id}") &&
    row.documentation.includes(message ? "message-get" : "mailfolder-get") && row.scopes.includes("Mail.Read"),
  "unverified locked copy lookup");
  return { source: row, group: { topic: "Mail", effect: "read", status: "review" } };
}

export function copyAliases(page: string) {
  assert(page.includes("the well-known folder names from the table below when accessing these folders.") &&
    page.includes("| deleteditems | The folder items are moved to when they're deleted.") &&
    page.includes('| msgfolderroot | The "Top of Information Store" folder.'), "review well-known folder checks");
}
