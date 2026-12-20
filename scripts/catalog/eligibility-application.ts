import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import type { Evidence, Source } from "./families.ts";

// These are exact navigation requests from the pinned inventory. Keep the
// version, source kind and named placeholders. In particular, permission to
// access a message does not turn the app's extension storage into mail content.
const extensions = new Map<string, string>();
const subscriptions = new Map<string, string>();
const group = "/groups/{group-id}";
const item = "/drives/{drive-id}/items/{driveItem-id}";
const extensionPages = new Map([
  ["GET", "opentypeextension-get"], ["PATCH", "opentypeextension-update"],
  ["POST", "opentypeextension-post-opentypeextension"], ["DELETE", "opentypeextension-delete"],
]);
const entity = ["GET", "PATCH", "DELETE"];

for (const version of ["v1.0", "beta"]) {
  function open(owner: string, path: string, kind: Source["kind"] = "operation") {
    const add = (method: string, suffix: string) =>
      extensions.set(version + " " + kind + " " + method + " " + path + "/extensions" + suffix, owner);
    add("POST", "");
    if (kind === "operation") add("GET", "");
    if (path.endsWith("/getByPath(path='{path}')")) return;
    if (kind === "operation") add("GET", "/$count");
    for (const method of entity) add(method, kind === "operation" ? "/{extension-id}" : "/{}");
  }

  for (const user of ["/me", "/users/{user-id}"]) {
    open("user", user);
    if (version === "v1.0") open("note", user + "/notes/{note-id}");
    for (const folder of ["", "/mailFolders/{mailFolder-id}", "/mailFolders/{mailFolder-id}/childFolders/{mailFolder-id1}"]) {
      open("message", user + folder + "/messages/{message-id}");
    }
    for (const folder of ["", "/contactFolders/{contactFolder-id}", "/contactFolders/{contactFolder-id}/childFolders/{contactFolder-id1}"]) {
      open("contact", user + folder + "/contacts/{contact-id}");
    }
    for (const calendar of ["/calendars/{calendar-id}", "/calendarGroups/{calendarGroup-id}/calendars/{calendar-id}"]) {
      open("event", user + calendar + "/events/{event-id}");
    }
    const list = user + "/todo/lists/{todoTaskList-id}";
    open("todotasklist", list);
    open("todotask", list + "/tasks/{todoTask-id}");
  }
  for (const owner of [group, "/me", "/users/{user-id}"]) {
    open("event", owner + "/events/{event-id}");
    open("event", owner + "/calendar/events/{event-id}");
  }
  open("group", group);
  for (const parent of [group, group + "/conversations/{conversation-id}"]) {
    const post = parent + "/threads/{conversationThread-id}/posts/{post-id}";
    open("post", post);
    open("post", post + "/inReplyTo");
  }
  if (version === "beta") {
    open("driveitem", item);
    open("driveitem", "/drive/items/{}", "documentation");
    open("note", "/users/{}/notes/{}", "documentation");
    for (const site of ["/sites/{site-id}", group + "/sites/{site-id}"]) {
      open("site", site);
      open("site", site + "/getByPath(path='{path}')");
    }
  }

  const lists = ["/drives/{drive-id}/list", "/shares/{sharedDriveItem-id}/list",
    "/sites/{site-id}/lists/{list-id}", group + "/sites/{site-id}/lists/{list-id}"];
  for (const path of [item, ...lists]) {
    const add = (method: string, suffix: string) =>
      subscriptions.set(version + " operation " + method + " " + path + "/subscriptions" + suffix, path === item ? "driveitem" : "list");
    for (const method of ["GET", "POST"]) add(method, "");
    for (const method of entity) add(method, "/{subscription-id}");
    add("GET", "/$count");
    add("GET", "/getVapidPublicKey()");
    add("POST", "/{subscription-id}/reauthorize");
  }
  for (const path of ["/drives/{}/list", "/drives/{}/root", "/groups/{}/drive/root", "/me/drive/root", "/sites/{}/lists/{}/drive/root"]) {
    subscriptions.set(version + " documentation GET " + path + "/subscriptions/socketIo", path.endsWith("/list") ? "list" : "driveitem");
  }
}

// The CLI locks the complete source inventory. Independently lock which typed
// routes this rule may match, even when only a subset is still pending.
function verify(routes: Map<string, string>, digest: string) {
  const entries = Array.from(routes, ([key, owner]) => key + " " + owner).sort();
  assert.equal(createHash("sha256").update(entries.join("\n")).digest("hex"), digest, "review application route changes");
}
verify(extensions, "b068087524d07098efe5aa0cf32a2082afda0b8de33b40c491d5035f74bdfeb8");
verify(subscriptions, "638a4c0f5a9f91dd82b89057742b8f6c7b809b84ec8cd7389dbe1d3cda56661d");

export function applicationData(source: Source, resources: Evidence["resourcePages"]) {
  if (!resources || !source.method || !source.path) return;
  const key = [source.version, source.kind, source.method, source.path].join(" ");
  const extension = extensions.get(key);
  const owner = extension ?? subscriptions.get(key);
  if (!owner) return;
  const pages = source.kind === "operation" ? source.documentation : [source.documentation];
  const expected = extension ? extensionPages.get(source.method) : "subscriptions-socketio";
  if (pages.some(slug => slug !== expected)) return;

  const evidence: string[] = [];
  const requireFact = (slug: string, fact: RegExp) => {
    const page = source.version + ":resources/" + slug + ".md";
    assert(fact.test(resources.get(page) ?? ""), "review application evidence " + page);
    evidence.push(page);
  };
  if (extension) {
    requireFact(owner, /^\|\s*extensions\s*\|\s*\[extension\]\((?:\.\.\/resources\/)?extension\.md\) collection\s*\|\s*The collection of open extensions defined for /im);
    requireFact("opentypeextension", /Extensions have no defined properties or structure, so you can store multiple values in a single extension\./);
    return { kind: "excluded" as const, evidence: evidence.join(", "),
      reason: "Open extensions store untyped application data separately from user-facing properties of the parent resource." };
  }
  requireFact(owner, /^\|\s*subscriptions\s*\|\s*\[subscription\](?:\[\]|\(subscription\.md\)) collection\s*\|\s*The set of subscriptions on the (?:item|list)\./m);
  requireFact("subscription", /allows a client app to receive change notifications about changes to data in Microsoft Graph\./);
  return { kind: "excluded" as const, evidence: evidence.join(", "),
    reason: "This request manages client application change notifications on a list or drive item." };
}
