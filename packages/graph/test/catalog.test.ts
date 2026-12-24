import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import test from "node:test";
import { delegatedScopes, discover } from "../src/catalog.ts";
import { abilities, scopesFor } from "../src/abilities.ts";
import { levelScopes } from "../src/scopes.ts";

test("the 54 published delegated scopes are unchanged and exclude identity-only permissions", () => {
  assert.equal(new Set(delegatedScopes).size, 54);
  assert.deepEqual(delegatedScopes.filter(s => !s.includes(".")), []);
  assert.equal(createHash("sha256").update(JSON.stringify(delegatedScopes.toSorted())).digest("hex"),
    "9a9bc9e88383856dfe6d21856379f2abf768733f10044734ab3dee09fbb58175");
});

test("discovery returns matching granted scopes only, including alternatives to narrower permissions", () => {
  assert.deepEqual(discover("GET /v1.0/me/messages", ["Mail.Read"])[0],
    { method: "GET", path: "/v1.0/me/messages", scopes: ["Mail.Read"] });
  assert.deepEqual(discover("mail", ["Mail.ReadBasic", "Mail.ReadWrite", "User.Read"])[0],
    { method: "GET", path: "/v1.0/me/messages", scopes: ["Mail.ReadWrite", "Mail.ReadBasic"] });
  assert.equal(discover("sendMail", ["Mail.Send"])[0]?.path, "/v1.0/me/sendMail");
  assert.deepEqual(discover("sendMail", ["Mail.Read"]), []);
  assert.deepEqual(discover("mail", []), []);
  assert.deepEqual(discover("contacts", ["Contacts.Read.Shared"]), []);
  assert.deepEqual(discover("calendar", ["Calendars.Read"])[0]?.path, "/v1.0/me/events");
  assert.throws(() => discover("x".repeat(257), delegatedScopes), { code: "invalid_arguments" });
});

test("native spelling, placeholders and function signatures retain version evidence", () => {
  const cases = [
    ["GET /me/messages/{id}", "Mail.Read", "/v1.0/me/messages/{message-id}"],
    ["beta sendmail", "Mail.Send", "/beta/me/sendMail"],
    ["/me/profile", "User.Read", "/beta/me/profile"],
    ["/me/drive/root/children", "Files.Read", "/v1.0/me/drive/root/children"],
    ["GET /me/drive/items/{id}/workbook/worksheets", "Files.ReadWrite", "/v1.0/me/drive/items/{driveItem-id}/workbook/worksheets"],
    ["/me/onenote/notebooks", "Notes.Read", "/v1.0/me/onenote/notebooks"],
    ["/me/todo/lists", "Tasks.Read", "/v1.0/me/todo/lists"],
    ["/me/contacts", "Contacts.Read", "/v1.0/me/contacts"],
    ["/me/joinedteams", "Team.ReadBasic.All", "/v1.0/me/joinedTeams"],
    ["/me/onlinemeetings", "OnlineMeetings.Read", "/v1.0/me/onlineMeetings"],
    ["/sites", "Sites.Read.All", "/v1.0/sites"],
    ["getSchedule", "Calendars.Read", "/v1.0/me/calendar/getSchedule"],
  ] as const;
  for (const [query, scope, path] of cases) assert.equal(discover(query, [scope])[0]?.path, path, query);
  assert.deepEqual(discover("/v1.0/me/profile", ["User.Read"]), []);
  assert.deepEqual(discover("/beta/me/drive/root/children", ["Files.Read"]), []);
  assert.match(discover("GET range(address", ["Files.ReadWrite"])[0]!.path, /range\(address='\{address\}'\)/);
});

test("broad discovery is bounded and deterministic without leaking unrelated grants or invalid placeholders", () => {
  const hits = discover("GET", delegatedScopes);
  assert.equal(hits.length, 12);
  assert.deepEqual(hits, discover("get", delegatedScopes.toReversed()));
  assert.ok(hits.every(h => h.method === "GET" && h.path.startsWith("/v1.0/")));
  assert.equal(new Set(hits.map(h => h.path)).size, hits.length);
  assert.deepEqual(discover("/chats/{id}}/messages/forwardToChat", delegatedScopes), []);
});

test("levels are cumulative, add nothing new, and only the first one lacks changes", () => {
  const { standard, elevated, "read-only": read } = levelScopes;
  assert.deepEqual([read.length, standard.length, elevated.length], [40, 48, 54]);
  const added = (level: string[], lower: string[]) => level.filter(scope => !lower.includes(scope)).toSorted();
  assert.ok(read.every(scope => standard.includes(scope) && !/ReadWrite|Send|Create/.test(scope)));
  assert.deepEqual(added(standard, read), ["Calendars.ReadWrite", "Contacts.ReadWrite", "Files.ReadWrite", "Mail.ReadWrite",
    "Notes.Create", "Notes.ReadWrite", "ShortNotes.ReadWrite", "Tasks.ReadWrite"]);
  assert.deepEqual(added(elevated, standard), ["ChannelMessage.Send", "Chat.ReadWrite", "ChatMessage.Send",
    "Mail.Send", "MailboxSettings.ReadWrite", "Sites.ReadWrite.All"]);
});

test("discovery suggests only what is switched on, before the limit of 12", () => {
  const read = abilities.filter(ability => ability.endsWith(".read"));
  const hits = discover("mail", scopesFor(read), read);
  assert.ok(hits.length === 12 && hits.every(hit => hit.method === "GET" || hit.path.endsWith("getMailTips")));
  const calendar = ["calendar.read", "calendar.edit"] as const;
  assert.deepEqual(discover("/me/messages", scopesFor(calendar), calendar), []);
  assert.ok(discover("POST /me/events", scopesFor(calendar), calendar).length > 0);
});
