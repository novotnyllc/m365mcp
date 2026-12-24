import assert from "node:assert/strict";
import test from "node:test";
import endpoints from "../src/endpoints.json" with { type: "json" };
import { abilities, abilityScopes, levelFor, needs, scopesFor, type Ability } from "../src/abilities.ts";
import { delegatedScopes } from "../src/scopes.ts";
import { graphRequest, type GraphGrant } from "../src/transport.ts";

const at = (path: string) => new URL("https://graph.microsoft.com/v1.0" + path);

test("every scope belongs to one switch, and the smallest application is used", () => {
  assert.deepEqual([...Object.values(abilityScopes).flat(), "User.Read"].toSorted(), [...delegatedScopes].toSorted());
  assert.equal(levelFor([]), "read-only");
  assert.equal(levelFor(abilities.filter(ability => ability.endsWith(".read"))), "read-only");
  assert.equal(levelFor(["calendar.read", "calendar.edit"]), "standard");
  assert.equal(levelFor(["mail.read", "mail.send"]), "elevated");
  assert.deepEqual(scopesFor(["tasks.read"]), ["User.Read", "Tasks.Read"]);
});

test("no known route is ever filed under a service whose permissions do not cover it", () => {
  const service = (ability: string) => ability.split(".")[0]!;
  let known = 0;
  for (const { method, path, scopes } of endpoints) {
    if (path === "/search/query") continue;
    const found = needs({ method: method as "GET" }, at(path.replace(/'?\{[^{}]+\}'?/g, "id")));
    if (!found?.length) continue;
    known++;
    // These translate mail IDs, or read people settings, room lists, personal notes and links through a profile permission. The stricter switch applies.
    if (/\/(?:translateExchangeIds|settings\/(?:itemInsights|contactMerge)|findRooms|findRoomLists|profile\/notes)|^\/me\/onenote$|licenseDetails|memberOf\/\{/.test(path)) continue;
    const covering = abilities.filter(ability => abilityScopes[ability].some(scope => scopes.includes(scope))).map(service);
    assert.ok(found.some(ability => covering.includes(service(ability))), method + " " + path + " " + found);
    if (method !== "GET" && !/getMailTips|getSchedule|findMeeting|getPresences|MemberGroups|MemberObjects|translateExchangeIds|getByIds/i.test(path)) {
      assert.ok(found.some(ability => !ability.endsWith(".read")), method + " " + path);
    }
  }
  assert.ok(known > 1650);
});

test("requests need the switch for every service they touch", () => {
  const cases: [string, string, unknown, string[] | undefined][] = [
    ["GET", "/me", undefined, []], ["GET", "/me/photo/$value", undefined, []], ["GET", "/me?$select=displayName,mailboxSettings", undefined, ["mail.read"]],
    ["GET", "/me?$expand=Calendar,messages", undefined, ["calendar.read", "mail.read"]],
    ["GET", "/me/messages('id')", undefined, ["mail.read"]], ["GET", "/users('sam@a.example')/messages", undefined, ["mail.read"]],
    ["GET", "/users/sam@a.example/calendar/events", undefined, ["calendar.read"]], ["POST", "/me/sendMail", {}, ["mail.send"]],
    ["POST", "/me/messages/id/createReply", {}, ["mail.edit"]], ["POST", "/me/messages/id/reply", {}, ["mail.send"]],
    ["POST", "/me/mailFolders/inbox/messageRules", {}, ["mail.settings"]],
    ["GET", "/me/messages/id/microsoft.graph.eventMessage/event", undefined, ["mail.read", "calendar.read"]],
    ...["microsoft.graph.send", "Microsoft.Graph.Reply", "microsoft.graph.eventMessage/forward", "newAction"].map(action =>
      ["POST", "/me/messages/id/" + action, {}, action.includes("event") ? ["mail.send", "calendar.edit"] : ["mail.send"]] as [string, string, unknown, string[]]),
    ["DELETE", "/me/messages/id/microsoft.graph.eventMessage", undefined, ["mail.edit", "calendar.edit"]],
    ["GET", "/users('o''brien@a.example')/messages", undefined, ["mail.read"]], ["GET", "/users(id='x')/messages", undefined, undefined],
    ["GET", "/groups(id='x')/conversations", undefined, undefined], ["GET", "/me/contacts%2f..%2fmessages", undefined, undefined], ["GET", "/me:/messages", undefined, undefined],
    ["GET", "/me/%256Dessages", undefined, undefined], ["GET", "/me?$expand=*", undefined, undefined],
    ["GET", "/teams/t/group/conversations", undefined, ["teams.read", "mail.read"]], ["GET", "/me/manager/outlook/masterCategories", undefined, ["people.read", "mail.read"]],
    ["GET", "/me/drive/items/i?$expand=createdByUser($select=mailboxSettings)", undefined, ["files.read", "people.read", "mail.read"]],
    ["GET", "/me/drive/items/i/createdByUser?$select=mailboxSettings", undefined, ["files.read", "people.read", "mail.read"]], ["GET", "/me/drive/items/i?$select=id,createdByUser", undefined, ["files.read"]],
    ["GET", "/me/drive/root/search(q='/onenote/')", undefined, ["files.read"]], ["GET", "/chats/19:a_b@thread.v2/messages", undefined, ["teams.read"]],
    ["GET", "/sites/a.example:/sites/x:/drive", undefined, ["files.read"]],
    ["PUT", "/users/other/drive/root:/x.txt:/content", "x", ["files.sites"]], ["PATCH", "/me/drive/items/i", { name: "driveId" }, ["files.edit"]],
    ["POST", "/me/drive/items/i/copy", '{"parentReference":{"driveId":"d"}}', ["files.sites"]],
    ["POST", "/me/drive/items/i/copy", { parentReference: { path: "/drives/d/root:/x" } }, ["files.sites"]],
    ["POST", "/me/drive/items/i/copy", { parentReference: { path: "/sites/s/drive/root:/x" } }, ["files.sites"]],
    ["PATCH", "/me/drive/items/i", { parentReference: { path: "/drive/root:/x" } }, ["files.edit"]],
    ["DELETE", "/me/drive/items/i/createdByUser/drive/items/j", undefined, ["files.sites", "people.read"]],
    ["GET", "/teams/t/owners/u/messages", undefined, ["teams.read", "people.read", "mail.read"]], ["POST", "/users/getByIds", {}, ["people.read"]],
    ["GET", "/me/drive/root/search(q='50%25;%20a:%2F..%2Fb')", undefined, ["files.read"]],
    ["GET", "/me/drive/root:/x/search(q='a:/createdByUser/messages/b')", undefined, undefined],
    ["GET", "/me/settings/workHoursAndLocations/recurrences", undefined, ["calendar.read"]], ["PATCH", "/users/x/settings/workHoursAndLocations", {}, ["calendar.edit"]],
    ["POST", "/me/translateExchangeIds", {}, ["mail.read"]], ["POST", "/directoryObjects/getByIds", {}, ["people.read"]],
    ["POST", "/me/events/id/forward", {}, ["calendar.edit"]], ["POST", "/me/calendar/getSchedule", {}, ["calendar.read"]],
    ["PUT", "/me/drive/root:/messages/plan.txt:/content", "x", ["files.edit"]], ["PATCH", "/drives/d/items/i", {}, ["files.sites"]],
    ["POST", "/me/drive/items/i/copy", { parentReference: { driveId: "d" } }, ["files.sites"]],
    ["GET", "/sites/s/onenote/pages", undefined, ["files.read", "notes.read"]], ["GET", "/teams/t/channels/c/filesFolder", undefined, ["teams.read", "files.read"]],
    ["POST", "/chats/c/messages", {}, ["teams.send"]], ["GET", "/chats/c/messages", undefined, ["teams.read"]],
    ["GET", "/me/manager/messages", undefined, ["people.read", "mail.read"]], ["GET", "/me/%6Dessages", undefined, ["mail.read"]], ["GET", "/me//messages", undefined, ["mail.read"]],
    ["GET", "/me/outlook/tasks", undefined, ["tasks.read"]], ["GET", "/contacts/id", undefined, ["people.read"]], ["GET", "/me/contacts", undefined, ["contacts.read"]],
    ["GET", "/me/settings", undefined, []], ["GET", "/me/extensions", undefined, undefined], ["GET", "/newThing", undefined, undefined], ["PATCH", "/me", {}, undefined], ["PUT", "/me/photo/$value", "x", undefined],
    ["POST", "/search/query", { requests: [{ entityTypes: ["message", "event"] }] }, ["mail.read", "calendar.read"]],
    ["POST", "/search/query", { requests: [{ entityTypes: ["event"] }, { EntityTypes: ["message"] }] }, ["calendar.read", "mail.read"]],
    ["POST", "/search/query", { requests: [{ entityTypes: ["event"] }, {}] }, undefined], ["POST", "/search/query", {}, undefined],
    ["POST", "/search/query", { requests: [{ entityTypes: ["bookmark"] }] }, undefined],
  ];
  for (const [method, path, body, expected] of cases) assert.deepEqual(needs({ method: method as "GET", body }, at(path)), expected, method + " " + path);
  assert.deepEqual(needs({}, at("/shares/s/driveItem"), "redeemSharingLink"), ["files.read", "files.edit"]);
});

test("a switched-off service never reaches Microsoft, directly or in a batch", async t => {
  const sent: string[] = [];
  t.mock.method(globalThis, "fetch", async (request: Request) => { sent.push(request.method + " " + new URL(request.url).pathname); return Response.json({}); });
  const grant = (selected: Ability[]): GraphGrant => ({ abilities: selected, dispatch: async prepare => prepare("synthetic")() });
  const calendar = grant(["calendar.read", "calendar.edit"]);
  await graphRequest(calendar, { method: "POST", path: "/v1.0/me/events", body: {} });
  for (const [input, missing] of [
    [{ path: "/v1.0/me/messages" }, ["mail.read"]], [{ path: "/beta/me/drive/root/children" }, ["files.read"]], [{ path: "/v1.0/me/extensions" }, []],
    [{ method: "POST", path: "/v1.0/$batch", body: { requests: [{ id: "1", method: "GET", url: "/me/events" }, { id: "2", method: "GET", url: "/me/messages" }] } }, ["mail.read"]],
  ] as const) await assert.rejects(graphRequest(calendar, input), { code: "turned_off", missing });
  await graphRequest(calendar, { method: "POST", path: "/v1.0/$batch", body: { requests: [{ id: "1", method: "GET", url: "/me/events" }] } });
  assert.deepEqual(sent, ["POST /v1.0/me/events", "POST /v1.0/$batch"]);
  await graphRequest(grant(abilities), { path: "/v1.0/me/extensions" });
  await assert.rejects(graphRequest(calendar, { path: "/v1.0/me?%20$select=mailboxSettings" }), { code: "invalid_arguments" });
  await assert.rejects(graphRequest(calendar, { method: "POST", path: "/v1.0/$batch", headers: { Prefer: "redeemSharingLink" },
    body: { requests: [{ id: "1", method: "GET", url: "/me/events" }] } }), { code: "invalid_arguments" });
});
