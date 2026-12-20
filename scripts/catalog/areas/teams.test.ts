import assert from "node:assert/strict";
import test from "node:test";
import { classify, type Source } from "../families.ts";
import { area, resolutions } from "./teams.ts";

function operation(method: string, path: string, ...documentation: string[]): Source {
  return { method, path, documentation, topic: "Teams", kind: "operation", id: method + path, version: "beta",
    subgroup: "synthetic", scopes: [], operationId: "synthetic", grouped: [], selector: path.split("/")[1] ?? "",
    body: method === "POST", parameters: [], unusual: false };
}

function gap(method: string, path: string, documentation: string): Source {
  const request = method + " " + path;
  return { kind: "documentation", topic: "Teams", id: request, version: "beta", subgroup: "synthetic",
    method, path, documentation, request, scopes: [] };
}

function decision(row: Source) {
  const family = classify(area, row);
  assert.ok(family, row.id);
  return family;
}

function distinctTargets(paths: string[]) {
  const targets = paths.map(path => decision(operation("GET", path)).target);
  assert.equal(new Set(targets).size, paths.length);
}

const team = "/teams/{team-id}";
const channel = team + "/channels/{channel-id}";
const chat = "/chats/{chat-id}";
const reply = channel + "/messages/{message-id}/replies";

test("direct, user, group, joined, deleted and template routes retain separate authority", () => {
  distinctTargets([chat, "/me" + chat, "/users/{user-id}" + chat]);
  distinctTargets(["/me/joinedTeams", "/users/{user-id}/joinedTeams", "/teams",
    "/me/teamwork/associatedTeams", "/users/{user-id}/teamwork/associatedTeams"]);
  distinctTargets([team, "/groups/{group-id}/team", "/me/joinedTeams/{id}", "/users/{id}/joinedTeams/{id}",
    "/teamwork/deletedTeams/{id}", "/teamTemplateDefinition/{id}/teamDefinition",
    "/teamwork/teamTemplates/{id}/definitions/{id}/teamDefinition"].map(prefix => prefix + "/channels/{id}/messages"));
  assert.match(decision(operation("GET", "/users/{id}/chats", "chat-list")).reason ?? "", /signed-in user/);
  assert.equal(decision(operation("PUT", "/groups/{id}/team")).effect, "create");
});

test("private and shared membership changes stay separate from inherited and incoming access", () => {
  distinctTargets([team + "/channels", team + "/incomingChannels", team + "/allChannels"]);
  distinctTargets([team + "/members", channel + "/members", channel + "/allMembers", channel + "/joinedUsers",
    channel + "/sharedWithTeams/{id}/allowedMembers", team + "/primaryChannel/members"]);
  const add = decision(operation("POST", channel + "/members", "channel-post-members"));
  assert.equal(add.effect, "membership");
  assert.match(add.reason ?? "", /private or shared/);
  const combined = operation("GET", chat + "/members/{id}", "conversationmember-get", "chat-get-members");
  assert.match(decision({ ...combined, version: "v1.0" }).reason ?? "", /unlisted ChannelMember.ReadWrite/);
  assert.equal(decision(operation("POST", team + "/members/add")).effect, "bulk membership");
  assert.equal(decision(operation("DELETE", channel + "/sharedWithTeams/{id}")).effect, "unshare");
  assert.equal(decision(operation("POST", channel + "/joinRequests/approve")).effect, "bulk membership");
  assert.equal(decision(gap("DELETE", "/teams/{}/incomingChannels/{}/$ref", "team-delete-incomingchannels")).effect, "unshare");
});

test("posting, quoting, forwarding, reactions, deletion and notification have distinct effects", () => {
  const message = chat + "/messages";
  for (const [path, effect] of [
    [message, "post"], [channel + "/messages", "post"], [reply, "reply"], [message + "/replyWithQuote", "reply"],
    [reply + "/{id}/setReaction", "react"], [message + "/{id}/unsetReaction", "unreact"],
    [message + "/{id}/softDelete", "soft delete"], [message + "/{id}/undoSoftDelete", "restore"],
    [chat + "/sendActivityNotification", "notify"], ["/teamwork/sendActivityNotificationToRecipients", "bulk notify"],
    [team + "/schedule/share", "share and notify"],
  ] as const) assert.equal(decision(operation("POST", path)).effect, effect);
  const forwarded = [message, channel + "/messages", reply].map(path =>
    decision(operation("POST", path + "/forwardToChat", "chatmessage-forwardtochat")));
  assert.equal(new Set(forwarded.map(f => f.target)).size, 3);
  for (const f of forwarded) {
    assert.equal(f.effect, "forward");
    assert.match(f.target, /destination chat/);
    assert.match(f.reason ?? "", /source access/);
  }
});

test("effect follows the action and includes possible provisioning on folder lookup", () => {
  assert.equal(decision(operation("POST", "/communications/getPresencesByUserId")).effect, "read");
  assert.equal(decision(operation("POST", "/teamwork/determineIfInteractionIsAllowed")).effect, "read");
  distinctTargets(["/communications/presences/{id}", "/me/presence", "/users/{id}/presence"]);
  assert.match(decision(operation("GET", channel + "/filesFolder", "channel-get-filesfolder")).effect, /provisioning/);
  assert.equal(decision(operation("POST", "/users/{id}/teamwork/deleteTargetedMessage")).effect, "delete");
  assert.equal(decision(operation("POST", "/me/presence/setStatusMessage")).effect, "write");
});

test("exclusions require matching evidence on the exact request, even with empty scope hints", () => {
  for (const source of [operation("DELETE", chat, "chat-delete"),
    operation("POST", channel + "/startMigration", "channel-startmigration"),
    operation("GET", "/teams", "teams-list"),
    operation("POST", team + "/tags/{id}/members", "teamworktagmember-post"),
    gap("GET", "/users/{}/chats/getAllMessages/delta", "chatmessage-delta"),
    gap("POST", "/teams/{}/schedule/timeOffRequests/{}/approveForUser", "schedulechangerequest-approveforuser")]) {
    const family = decision(source);
    assert.equal(family.status, "excluded");
    assert.equal(family.evidence, source.kind === "operation" ? source.documentation[0] : source.documentation);
  }
  for (const source of [operation("DELETE", chat), operation("DELETE", chat, "chat-get"),
    operation("DELETE", "/me" + chat, "chat-delete"), operation("POST", "/groups/{id}/team/completeMigration"),
    operation("GET", "/users/{}/chats/getAllMessages()", "chats-getallmessages"),
    gap("POST", "/teams/{}/schedule/timeOffRequests/{}/approve", "timeoffrequest-approve"),
    gap("PATCH", "/teams/(team-id)/channels/{}/messages/{}", "chatmessage-update")]) {
    assert.equal(decision(source).status, "review");
  }
});

test("unexpected verbs, parents, actions and documentation-only paths fail closed", () => {
  for (const row of [operation("POST", team + "/incomingChannels"), operation("GET", chat + "/members/add"),
    operation("POST", chat + "/messages/forwardToTeam"), operation("GET", channel + "/planner/plans"),
    operation("POST", "/me/teamwork/installedApps/{id}/upgrade"),
    operation("POST", "/users/{id}/teamwork/installedApps/{id}/upgrade"),
    operation("GET", "/users/{id}/chats/getAllMessages")]) assert.equal(classify(area, row), undefined);
});

test("Shifts proof pairs use the exact joined team, owner, publication state and typed collection", () => {
  const rows = resolutions.filter(r => r.kind === "selected" && r.transportId.startsWith("teams.schedule."));
  assert.equal(rows.length, 21);
  for (const proof of rows) {
    assert.ok(proof.kind === "selected");
    assert.equal(proof.scope, "Schedule.Read.All");
    assert.match(proof.path, /^\/teams\/\{team-id\}\/schedule(?:\/|$)/);
    assert.doesNotMatch(proof.path, /offerShiftRequests/);
    assert.doesNotMatch(proof.projection, /userId|senderUserId|draft|ReasonId|Message|location|notes/i);
    const { consumes, produces, shifts, pagingKey, skipTop, skipSelect } = JSON.parse(proof.preconditions);
    assert.deepEqual(consumes.teamId, { kind: "teams.team", from: ["teams.joined"] });
    assert.equal(shifts.owner, shifts.resource.endsWith("Request") ? "senderUserId" :
      ["shift", "timeOff", "timeCard"].includes(shifts.resource) ? "userId" : undefined);
    const published = new Map([["shift", "sharedShift"], ["timeOff", "sharedTimeOff"], ["dayNote", "sharedDayNote"], ["openShift", "sharedOpenShift"]]);
    assert.equal(shifts.published, published.get(shifts.resource));
    assert.equal(skipSelect, true);
    if (proof.paging === "page") {
      assert.equal(pagingKey, shifts.resource === "timeCard" ? "$skipToken" : undefined);
      assert.equal(skipTop, shifts.resource === "timeCard" ? undefined : true);
      assert.deepEqual(produces, { field: "id", kind: "teams.schedule." + shifts.resource });
    } else if (shifts.resource !== "schedule") {
      const list = rows.find(r => r.kind === "selected" && r.path === proof.path.slice(0, proof.path.lastIndexOf("/")));
      assert.ok(list?.kind === "selected");
      assert.deepEqual(consumes.entryId, { kind: proof.transportId, from: [list.transportId], parents: ["teamId"] });
      assert.deepEqual(JSON.parse(list.preconditions).shifts, shifts);
    }
  }
});

test("reviewed read pairs preserve authority, projection and request shape across versions", () => {
  const reads = resolutions.filter(r => r.kind !== "excluded" && r.kind !== "alias" && r.effect === "read");
  const selected = reads.filter(r => r.kind === "selected");
  assert.equal(selected.length, 89);
  const betaOnly = ["teams.channelTags", "teams.channelTag", "teams.channelTagMembers", "teams.channelTagMember",
    "teams.sections", "teams.section", "teams.sectionItems", "teams.accessMembers", "teams.accessMember"];
  const stableOnly = ["teams.tags", "teams.tagMembers", "teams.allChannelMembers"];
  assert.equal(reads.length, selected.length * 2 - stableOnly.length - betaOnly.length);
  for (const route of selected) {
    assert.ok(route.kind === "selected");
    const { kind, version, sourceId, reason, siblings, ...proof } = route;
    if (proof.transportId === "teams.members") assert.deepEqual(siblings?.map(s => s.transportId), ["teams.members.select"]);
    else assert.equal(siblings, undefined);
    assert.equal(kind, "selected");
    if (betaOnly.includes(proof.transportId)) {
      assert.equal(version, "beta");
      const stable = resolutions.find(r => r.sourceId === sourceId.replace(/^beta:/, "v1.0:"));
      if (proof.transportId === "teams.accessMembers") assert.ok(stable?.kind === "selected" && stable.transportId === "teams.allChannelMembers");
      else assert.equal(stable, undefined);
      assert.equal(proof.method, "GET");
      const pre = JSON.parse(proof.preconditions);
      if (proof.transportId.startsWith("teams.access")) {
        assert.equal(proof.scope, "ChannelMember.Read.All");
        assert.deepEqual(pre.consumes.channelId.parents, ["teamId"]);
        assert.equal(pre.skipSelect, true);
        if (proof.paging === "page") {
          assert.equal(pre.skipTop, true);
          assert.deepEqual(pre.produces, { field: "id", kind: "teams.accessMember" });
        } else {
          assert.deepEqual(pre.consumes.memberId,
            { kind: "teams.accessMember", from: ["teams.accessMembers"], parents: ["teamId", "channelId"] });
        }
      } else if (proof.transportId.startsWith("teams.section")) {
        assert.equal(pre.teamsSelf, true);
        assert.equal(proof.scope, "TeamworkSection.Read");
        if (proof.transportId !== "teams.sectionItems") assert.equal(pre.sectionType, "userDefined");
        if (proof.transportId !== "teams.sections") assert.deepEqual(pre.consumes.sectionId.from, ["teams.sections"]);
      } else {
        assert.equal(proof.scope, "TeamworkTag.Read");
        assert.deepEqual(pre.consumes.channelId.parents, ["teamId"]);
        if (proof.paging === "page") assert.equal(pre.pagingKey, "$skiptoken");
      }
      continue;
    }
    assert.equal(version, "v1.0");
    assert.ok(reason.length > 0);
    assert.equal(proof.method, "GET");
    assert.equal(proof.effect, "read");
    if (proof.transportId === "teams.memberPresence") {
      assert.equal(proof.path, "/users/{user-id}/presence");
      assert.equal(proof.scope, "Presence.Read.All");
      assert.deepEqual(JSON.parse(proof.preconditions).consumes,
        { userId: { kind: "teams.participant", from: ["teams.chatMember"], global: true } });
    } else if (proof.transportId === "teams.participantTeams") {
      assert.equal(proof.path, "/users/{user-id}/joinedTeams");
      assert.equal(proof.scope, "Team.ReadBasic.All");
      assert.deepEqual(JSON.parse(proof.preconditions).consumes,
        { userId: { kind: "teams.participant", from: ["teams.chatMember"], global: true } });
    } else if (proof.transportId.startsWith("teams.user")) {
      assert.ok(proof.path.startsWith("/users/{user-id}/chats/{chat-id}"));
      const pre = JSON.parse(proof.preconditions);
      assert.equal(pre.teamsSelf, true);
      assert.equal(pre.args.userId, undefined);
      assert.deepEqual(pre.consumes.chatId, { kind: "teams.chat", from: ["teams.chatViews"] });
      assert.equal(proof.scope, proof.path.includes("/messages") ? "Chat.Read" : "Chat.ReadBasic");
    } else if (proof.transportId === "teams.myLocale") {
      assert.equal(proof.path, "/users/{user-id}/teamwork");
      assert.equal(proof.scope, "UserTeamwork.Read");
      assert.deepEqual(JSON.parse(proof.preconditions), { skipSelect: true, teamsSelf: true });
    } else assert.doesNotMatch(proof.path, /users|groups|filesFolder|deletedTeams|targetedMessages/);
    const other = resolutions.find(r => r.sourceId === sourceId.replace(/^v1\.0:/, "beta:"));
    if (stableOnly.includes(proof.transportId)) {
      if (proof.transportId === "teams.allChannelMembers") {
        assert.ok(other?.kind === "selected" && other.transportId === "teams.accessMembers");
        assert.equal(JSON.parse(proof.preconditions).produces, undefined);
        continue;
      }
      assert.equal(other, undefined);
      assert.equal(proof.paging, "page");
      assert.equal(JSON.parse(proof.preconditions).skipTop, undefined);
      continue;
    }
    assert.ok(other && other.kind === "alternate");
    const documentation = proof.transportId === "teams.schedule.timeCards" ? "timecard-list" :
      proof.transportId === "teams.schedule.dayNotes" ? "daynote-list" : proof.documentation;
    assert.deepEqual(other, { ...proof, documentation, kind: "alternate", version: "beta", sourceId: other.sourceId, reason: other.reason });
  }
  const check = (path: string, scope: string, documentation: string) => {
    const match = selected.find(row => row.kind === "selected" && row.path === path);
    assert.ok(match && match.kind === "selected");
    assert.equal(match.scope, scope);
    assert.equal(match.documentation, documentation);
  };
  check("/me/joinedTeams", "Team.ReadBasic.All", "user-list-joinedteams");
  check("/me/teamwork/associatedTeams", "Team.ReadBasic.All", "associatedteaminfo-list");
  check("/me/chats/{chat-id}/members", "Chat.ReadBasic", "chat-list-members");
  check(channel + "/doesUserHaveAccess(userId='@userId',tenantId='@tenantId',userPrincipalName='@userPrincipalName')",
    "ChannelMember.Read.All", "channel-doesuserhaveaccess");
  check("/me/presence", "Presence.Read", "presence-get");
  check("/communications/presences/{presence-id}", "Presence.Read.All", "presence-get");
  check("/me/chats/{chat-id}", "Chat.ReadBasic", "chat-get");
  check("/me/chats/{chat-id}/messages", "Chat.Read", "chat-list-messages");
  check("/me/chats/{chat-id}/messages/{chatMessage-id}", "Chat.Read", "chatmessage-get");
  check("/teams/{team-id}/tags", "TeamworkTag.Read", "teamworktag-list");
  check("/teams/{team-id}/members", "TeamMember.Read.All", "team-list-members");
  check(channel + "/members", "ChannelMember.Read.All", "channel-list-members");
  check(channel + "/allMembers", "ChannelMember.Read.All", "channel-list-allmembers");
  check(channel + "/messages", "ChannelMessage.Read.All", "channel-list-messages");
  check("/chats", "Chat.ReadBasic", "chat-list");
  check(chat + "/messages", "Chat.Read", "chat-list-messages");
});

test("only delegated chat listing aliases the signed-in user's chat visibility list", () => {
  const aliases = resolutions.filter(row => row.kind === "alias");
  assert.deepEqual(aliases.map(row => row.sourceId), ["v1.0:users.ListChats", "beta:users.ListChats"]);
  for (const row of aliases) {
    assert.ok(row.kind === "alias");
    const own = resolutions.find(r => r.sourceId === row.version + ":me.ListChats");
    assert.ok(own && (own.kind === "selected" || own.kind === "alternate"));
    assert.equal(own.path, "/me/chats");
    assert.equal(own.transportId, "teams.chatViews");
    assert.equal(own.scope, "Chat.ReadBasic");
    assert.equal(JSON.parse(own.preconditions).args, undefined);
    assert.deepEqual(row, { ...own, target: "users", path: "/users/{user-id}/chats", sourceId: row.version + ":users.ListChats",
      reason: row.reason, kind: "alias" });
  }
});

test("selected actions prove separate mention authorities and one explicit forward destination", () => {
  const actions = resolutions.flatMap(r => r.kind === "selected" && r.effect === "write" ? [r] : []);
  assert.equal(actions.length, 16);
  const all = actions.flatMap(r => [r, ...r.siblings ?? []]);
  assert.equal(all.length, 19);
  assert.equal(new Set(all.map(a => a.authority)).size, 19);
  for (const proof of all) {
    assert.equal(proof.method, "POST");
    assert.equal(proof.authority, proof.transportId);
    assert.equal(proof.version, proof.familyEffect === "forward" ? "beta" : "v1.0");
    assert.doesNotMatch(proof.path, /users|groups|incomingChannels|deletedTeams|teamDefinition/);
    assert.ok(proof.preflights && proof.preflights.length >= 2);
    for (const [i, check] of proof.preflights.entries()) {
      assert.equal(check.method, "GET");
      assert.equal(check.version, "v1.0");
      assert.equal(check.consumer, proof.sourceId.slice(proof.version.length + 1));
      assert.equal(check.authority, proof.transportId);
      assert.equal(check.transportId, proof.transportId + ".preflight" + (i ? i + 1 : ""));
    }
    const pre = JSON.parse(proof.preconditions);
    if (proof.familyEffect === "forward") {
      assert.equal(proof.scope, "ChatMessage.Send");
      assert.equal(proof.preflights.length, 5);
      assert.ok(pre.requiresRights.includes("teams.postChat"));
      assert.deepEqual(proof.preflights.map(t => JSON.parse(t.preconditions).destination), [false, false, false, true, true]);
      assert.deepEqual(proof.preflights.slice(-2).map(t => t.sourceId), ["v1.0:chats.chat.GetChat", "v1.0:chats.ListMembers"]);
    }
  }
  for (const parent of actions.filter(a => a.siblings)) {
    const mention = parent.siblings?.[0];
    assert.ok(mention && mention.preflights);
    assert.equal(mention.sourceId, parent.sourceId);
    assert.ok(JSON.parse(mention.preconditions).requiresRights.includes(parent.authority));
    assert.match(mention.preflights.at(-1)?.path ?? "", /\/members\/\{conversationMember-id\}$/);
  }
});
