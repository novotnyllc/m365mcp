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
      // Every choice includes reading its service, and editing sites includes the person's own files.
      const held = found.flatMap(ability => [ability, service(ability) + ".read" as Ability, ...ability === "files.sites" ? ["files.edit" as const] : []]);
      assert.ok(held.some(ability => abilityScopes[ability].some(scope => scopes.includes(scope))), method + " " + path + " " + found);
    }
  }
  assert.ok(known > 1650);
});

test("each mail action needs the switches for what it does, and an unlisted one is refused", () => {
  const cases: [string, string[] | undefined][] = [
    ...["me/sendMail", ...["send", "reply", "replyAll", "forward"].map(action => "me/messages/id/" + action)].map(path => [path, ["mail.send"]] as [string, string[]]),
    ...["me/mailFolders/inbox/updateAllMessagesReadState", "me/mailFolders/inbox/microsoft.graph.updateAllMessagesReadState", "me/mailFolders/inbox/move",
      ...["reportMessage", "markAsJunk", "move", "copy", "permanentDelete", "createReply", "createReplyAll", "createForward", "attachments/createUploadSession"]
        .map(action => "me/messages/id/" + action)].map(path => [path, ["mail.edit"]] as [string, string[]]),
    ["me/messages/id/unsubscribe", ["mail.send", "mail.edit"]], ["me/inferenceClassification/overrides", ["mail.settings", "mail.edit"]],
    ["me/messages/id/newAction", undefined], ["me/messages/id/calendarSharingMessage/accept", undefined], ["me/mailFolders/inbox/userConfigurations", undefined],
  ];
  for (const [path, expected] of cases) for (const route of [path, path.replace(/^me/, "users/sam@a.example")]) {
    assert.deepEqual(needs({ method: "POST", body: {} }, at("/" + route)), expected, route);
  }
});

test("a change with an encoded slash is refused, except in quoted text and file paths", () => {
  for (const [method, path, expected] of [
    ["POST", "/me/messages/id/send%2Fattachments", undefined], ["POST", "/me/messages/id/send%2fattachments", undefined], ["POST", "/me/messages/id/send%5Cattachments", undefined],
    ["PATCH", "/me/messages/a%2Fb", undefined], ["DELETE", "/me/drive/items/i%2Fchildren", undefined], ["POST", "/chats/c%2Fmessages", undefined], ["POST", "/me/events/id/send%252Fforward", undefined],
    ["GET", "/me/messages/a%2Fb/attachments", ["mail.read"]], ["PATCH", "/me/messages('a%2Fb')", ["mail.edit"]],
    ["PUT", "/me/drive/root:/a%2Fb.txt:/content", ["files.edit"]], ["PUT", "/me/drive/root:%2Fa%2Fb.txt:/content", ["files.edit"]],
    ["PATCH", "/me/drive/items/i/workbook/worksheets/s/range(address='A%2FB')", ["files.edit"]],
    ["POST", "/me/todo/lists(%2F..%2F..%2FsendMail)", undefined], ["POST", "/me/drive/items/I/children(%2F..%2F..%2F..%2F..%2FsendMail)", undefined], ["POST", "/me/messages/x/attachments(%2Fsend)", undefined],
    ["POST", "/me/todo/lists(%2FsendMail)", undefined],
  ] as const) assert.deepEqual(needs({ method }, at(path)), expected, method + " " + path);
});

test("a dot segment is refused wherever its slashes are encoded, except in search text", () => {
  for (const [method, path] of [
    ["GET", "/me/drive/root:/a%2F..%2F..%2F..%2Fmessages"], ["POST", "/me/drive/root:/x%2F..%2F..%2F..%2F..%2Fme%2FsendMail"], ["PATCH", "/me/messages('x%2F..%2F..%2FmailboxSettings')"],
    ["GET", "/me/messages('x%2F..%2F..%2Fdrive')"], ["GET", "/me/drive/root:/a%2F.%2Fb"], ["PUT", "/me/drive/root:/a%252F%252E%252E%252Fb:/content"], ["GET", "/me/drive/root:/a%2F.."],
    ["POST", "/me/drive/root:/x%5C..%5C..%5C..%5C..%5Cme%5CsendMail"], ["PATCH", "/me/messages('x%5C..%5C..%5CmailboxSettings')"], ["GET", "/me/drive/root:/a%5C..%5C..%5C..%5Cmessages"],
    ["PATCH", "/me/messages/search(q='x%2F..%2F..%2FmailboxSettings')"], ["GET", "/me/messages/search(q='x%2F..%2F..%2Fdrive')"], ["POST", "/me/drive/root/search(q='x%2F..%2Fy')"],
  ] as const) assert.equal(needs({ method }, at(path)), undefined, method + " " + path);
  for (const [path, expected] of [
    ["/me/drive/root:/.config%2F..notes%2Fa...txt:/content", ["files.read"]], ["/me/drive/root:/100%25.txt", ["files.read"]], ["/me/drive/root/search(q='a%2F..%2Fb')", ["files.read"]],
    ["/me/drive/root:/a%5Cb.txt:/content", ["files.read"]],
  ] as const) assert.deepEqual(needs({}, at(path)), expected, path);
});

test("every settings change needs the settings switch, and the same names elsewhere also need edit", () => {
  for (const name of ["mailboxSettings", "messageRules", "masterCategories", "inferenceClassification"]) {
    for (const path of ["/me/messages/id/extensions/", "/me/mailFolders/inbox/messages/id/extensions/", "/me/messages/id/attachments/", "/me/mailFolders/"]) {
      if (path + name === "/me/mailFolders/messageRules") continue;
      assert.deepEqual(needs({ method: "PATCH", body: {} }, at(path + name)), ["mail.settings", "mail.edit"], path + name);
    }
  }
  for (const path of ["/me/mailboxSettings", "/users/u/mailboxSettings", "/me/outlook/masterCategories/c", "/me/mailFolders/inbox/messageRules/r", "/me/mailFolders('inbox')/messageRules/r",
    "/me/mailFolders/a/childFolders/b/messageRules/r", "/me/mailFolders/a/microsoft.graph.mailSearchFolder/messageRules/r"]) {
    assert.deepEqual(needs({ method: "PATCH", body: {} }, at(path)), ["mail.settings"], path);
  }
  for (const method of ["POST", "PUT", "PATCH", "DELETE"] as const) for (const owner of ["/me", "/users/U"]) for (const cast of ["", "microsoft.graph."]) {
    const same = (path: string, expected: string[]) => assert.deepEqual(needs({ method, body: {} }, at(owner + path)), expected, method + " " + owner + path);
    for (const key of ["(id='inbox')", "('inbox')", "(inbox)", "()", "/inbox", "/inbox/childFolders(id='b')"]) for (const rule of ["", "/R", "('R')", "(id='R')"]) {
      same("/" + cast + "mailFolders" + key + "/" + cast + "messageRules" + rule, ["mail.settings"]);
    }
    for (const key of ["", "()", "('c')", "(id='c')", "/c"]) {
      same("/" + cast + "mailboxSettings" + key, ["mail.settings"]);
      same("/outlook/" + cast + "masterCategories" + key, ["mail.settings"]);
      same("/" + cast + "inferenceClassification" + key + "/overrides/o", ["mail.settings", "mail.edit"]);
    }
    for (const path of ["messages/messageRules", "inbox/microsoft.graph.microsoft.graph.messageRules"]) same("/mailFolders/" + path + "/R", ["mail.settings", "mail.edit"]);
  }
  assert.deepEqual(needs({ method: "POST" }, at("/me/messages/AAmessagerulesAA/send")), ["mail.settings", "mail.edit", "mail.send"]);
  assert.deepEqual(needs({ method: "PATCH" }, at("/me/messages/AAmessagerulesAA/microsoft.graph.eventMessage")), ["mail.settings", "calendar.edit", "mail.edit"]);
});

test("a segment with an outer space is refused, and names with inner spaces work", () => {
  for (const path of ["/me/mailFolders/inbox/messageRules%20/R", "/me/drive/items/I/createdByUser%20/mailboxSettings", "/me/drive/items/I/%20createdByUser/mailboxSettings", "/me/drive/items/I/createdByUser%09/mailboxSettings"]) {
    for (const method of ["GET", "PATCH"] as const) assert.equal(needs({ method }, at(path)), undefined, method + " " + path);
  }
  for (const path of ["/me/drive/items/i/workbook/worksheets/Cash%20Flow/usedRange", "/me/drive/root/children/my%20file.txt/content", "/sites/s/lists/My%20List/items", "/me/drive/root:/my%20file%20.txt:/content"]) {
    assert.deepEqual(needs({}, at(path)), ["files.read"], path);
  }
  assert.deepEqual(needs({ method: "PATCH" }, at("/me/messages('%20a b%20')")), ["mail.edit"]);
});

test("a wildcard, an alias or options in the body are refused, and quoted text is not a wildcard", () => {
  for (const value of ["Namespace.*", "attachments.*", "a:*", "a|*", "\u200b*", "a,\u200b@p", "a\n*", "%2A", "a('x')*", "a($filter=b eq 'x' or *)"]) {
    assert.equal(needs({}, at("/me/messages?$expand=" + encodeURIComponent(value))), undefined, value);
    assert.equal(needs({}, at("/me?$select=" + encodeURIComponent(value))), undefined, value);
  }
  for (const filter of ["contentType eq '*/*'", "name eq 'a,@b'", "name eq 'it''s 100%*'"]) {
    assert.deepEqual(needs({}, at("/me/messages/id?$expand=" + encodeURIComponent("attachments($filter=" + filter + ")"))), ["mail.read"], filter);
  }
  for (const path of ["/me/events", "/me/chats", "/me/drive/root/children", "/me/messages", "/me", "/users"]) {
    for (const query of ["/$query", "/$query%20", "/%20$query", "/%09$query"]) {
      assert.equal(needs({ method: "POST", body: "$expand=messages" }, at(path + query)), undefined, path + query);
    }
  }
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
    ...["microsoft.graph.send", "Microsoft.Graph.Reply", "microsoft.graph.eventMessage/forward"].map(action =>
      ["POST", "/me/messages/id/" + action, {}, action.includes("event") ? ["mail.send", "calendar.edit"] : ["mail.send"]] as [string, string, unknown, string[]]),
    ["DELETE", "/me/messages/id/microsoft.graph.eventMessage", undefined, ["mail.edit", "calendar.edit"]],
    ["GET", "/users('o''brien@a.example')/messages", undefined, ["mail.read"]], ["GET", "/users(id='x')/messages", undefined, undefined],
    ["GET", "/groups(id='x')/conversations", undefined, undefined], ["GET", "/me/contacts%2f..%2fmessages", undefined, undefined], ["GET", "/me:/messages", undefined, undefined],
    ["GET", "/me/%256Dessages", undefined, undefined], ["GET", "/me?$expand=*", undefined, undefined],
    ["GET", "/me?$expand=manager($expand=*)", undefined, undefined], ["GET", "/me?$expand=manager($levels=1;$select=id,*)", undefined, undefined],
    ["GET", "/me?$select=*", undefined, undefined], ["GET", "/me?$select=@p&@p=mailboxSettings", undefined, undefined], ["GET", "/me?$expand=@p&@p=messages", undefined, undefined],
    ["GET", "/me/drive/items/i?$expand=createdByUser($select=*)", undefined, undefined], ["GET", "/me/drive/items/i/createdByUser?$select=*", undefined, undefined],
    ["GET", "/me/messages?$select=*", undefined, ["mail.read"]], ["GET", "/me/drive/root/children?$expand=thumbnails($select=large)", undefined, ["files.read"]],
    ["DELETE", "/teams/t/owners/u/messages/m", undefined, ["teams.send", "people.read", "mail.edit", "mail.send", "mail.settings"]],
    ["DELETE", "/me/drive/items/i/retentionLabel", undefined, ["files.sites"]], ["POST", "/me/drive/root:/x.docx:/assignSensitivityLabel", {}, ["files.sites"]],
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
