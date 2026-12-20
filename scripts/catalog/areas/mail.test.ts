import { filingChanges } from "../../../packages/graph/src/changes/mail-filing.ts";
import { filingProof, verifyFilingPair } from "../resolution-mail-filing.ts";
import { filingResolutions } from "./mail-filing.proofs.ts";
import { draftProof, identityLookup } from "../resolution-mail-drafts.ts";
import assert from "node:assert/strict";
import test from "node:test";
import { actions, copy, draftActions, reviewedActions } from "../../../packages/graph/src/changes/mail-actions.ts";
import { reads } from "../../../packages/graph/src/reads/mail.ts";
import { resolveSources, trustedChanges, trustedReads, verifyPrerequisites, type SiblingProof, type Resolution } from "../resolution.ts";
import { classify, documentationSource, families, type Source } from "../families.ts";
import { actionResolutions, area, copyResolution, deltaResolutions, draftResolutions, groupResolutions, resolutions, ruleResolution, sharedResolutions } from "./mail.ts";

function operation(method: string, path: string, pages: string[] = [], version = "beta") {
  const row: Source = {
    kind: "operation", id: "example", topic: "Mail", subgroup: "mail", scopes: [], version, method, path,
    documentation: pages, operationId: "example", grouped: [], selector: path.split("/")[1] ?? "",
    unusual: false, body: method === "POST", parameters: [],
  };
  return classify(area, row);
}

function gap(method: string, path: string, documentation: string) {
  return classify(area, {
    kind: "documentation", id: "example", topic: "Mail", subgroup: "mail", scopes: [], version: "beta",
    method, path, documentation, request: method + " " + path,
  });
}

test("mail targets retain account, parent, group and delegate distinctions", () => {
  const own = operation("GET", "/me/messages/{message-id}");
  const named = operation("GET", "/users/{user-id}/messages/{message-id}");
  const folder = operation("GET", "/me/mailFolders/{mailFolder-id}/messages/{message-id}");
  assert.equal(own?.target, "own mailbox");
  assert.equal(named?.target, "named user mailbox");
  assert.match(named?.reason ?? "", /delegated access/);
  assert.match(folder?.target ?? "", /folder/);
  const thread = "/groups/{group-id}/threads/{conversationThread-id}";
  const post = thread + "/posts/{post-id}";
  assert.match(operation("POST", thread + "/reply")?.effect ?? "", /post and notify/);
  assert.equal(operation("POST", post + "/forward")?.effect, "send");
  assert.match(operation("GET", post + "/inReplyTo/attachments")?.target ?? "", /group mailbox .*parent/);
  assert.notEqual(operation("GET", post + "/attachments")?.target, operation("GET", post + "/inReplyTo/attachments")?.target);
  assert.equal(operation("GET", "/groups/{group-id}/messages"), undefined);
  assert.equal(operation("GET", "/me/threads"), undefined);
});

test("read-only POST, draft creation, mutable delivery and destructive operations stay separate", () => {
  for (const path of ["/me/getMailTips", "/me/translateExchangeIds"]) assert.equal(operation("POST", path)?.effect, "read");
  const msg = "/me/messages/{message-id}";
  for (const suffix of ["createForward", "createReply", "createReplyAll"]) {
    assert.equal(operation("POST", msg + "/" + suffix)?.effect, "draft");
  }
  for (const suffix of ["forward", "reply", "replyAll"]) assert.equal(operation("POST", msg + "/" + suffix)?.effect, "send");
  assert.equal(operation("POST", "/me/sendMail")?.effect, "send");
  assert.equal(operation("POST", msg + "/send")?.effect, "send existing draft");
  assert.match(operation("PATCH", msg)?.reason ?? "", /draft-only/);
  assert.equal(operation("POST", msg + "/permanentDelete")?.effect, "permanent delete");
  assert.equal(operation("PUT", msg + "/$value")?.effect, "overwrite");
  assert.equal(operation("POST", msg + "/newAction"), undefined);
  assert.equal(operation("PATCH", msg + "/send"), undefined);
});

test("preview actions keep approval consequences and the exact documented recall target", () => {
  const recall = gap("POST", "/me/mailFolders/sentitems/messages/{}/recall", "message-recall");
  assert.equal(recall?.status, "review");
  assert.match(recall?.target ?? "", /Sent Items/);
  assert.match(recall?.reason ?? "", /202/);
  assert.equal(gap("POST", "/me/messages/{}/recall", "message-recall"), undefined);
  const unsubscribe = "/users/{user-id}/messages/{message-id}/unsubscribe";
  assert.equal(operation("POST", unsubscribe)?.effect, "send and delete");
  assert.match(operation("POST", unsubscribe)?.reason ?? "", /mailto/);
  assert.equal(operation("POST", unsubscribe, [], "v1.0"), undefined);
  const folder = "/me/mailFolders/{mailFolder-id}";
  assert.equal(operation("POST", folder + "/updateAllMessagesReadState")?.effect, "bulk write");
  assert.match(operation("GET", folder + "/operations/{mailFolderOperation-id}")?.reason ?? "", /before polling/);
  assert.match(gap("PATCH", "/me/mailFolders/inbox/messageRules/{}", "messagerule-update")?.reason ?? "", /forward/);
});

test("missing documentation does not imply app-only permission or alias equivalence", () => {
  const note = gap("GET", "/users/{}/notes", "user-list-notes");
  assert.match(note?.reason ?? "", /ShortNotes.Read/);
  assert.equal(note?.status, "review");
  assert.equal(operation("GET", "/me/onenote/pages"), undefined);
  assert.notEqual(note?.task, gap("GET", "/users/{}/notes", "singlevaluelegacyextendedproperty-get")?.task);
  assert.equal(gap("GET", "/groups/{}/threads/{}/posts/{}/attachments/{}/$value", "attachment-get")?.effect, "read");
  assert.match(gap("POST", "/users/{}/messages/{}/event/permanentDelete", "event-permanentdelete")?.reason ?? "", /calendar/);
  assert.equal(operation("GET", "/me/mailFolders/{mailFolder-id}/userConfigurations")?.status, "review");
});

test("retirement requires the beta route and its specific retirement page", () => {
  const tasks = "/me/outlook/tasks";
  const evidence = ["outlookuser-list-tasks"];
  assert.equal(operation("GET", tasks, evidence)?.status, "excluded");
  assert.equal(operation("GET", tasks, [], "beta")?.status, "review");
  assert.equal(operation("POST", tasks, evidence)?.status, "review");
  assert.equal(operation("POST", tasks + "/{outlookTask-id}/permanentDelete", evidence)?.status, "review");
  const message = "/me/messages/{message-id}/";
  assert.equal(operation("POST", message + "markAsJunk", ["message-markasjunk"])?.status, "excluded");
  assert.equal(operation("POST", message + "markAsNotJunk", ["message-markasjunk"])?.status, "review");
  assert.equal(operation("POST", message + "reportMessage", ["message-reportmessage"])?.status, "review");
});

test("MIME import stays deferred for both selectors and folder depths, not MIME reading", () => {
  for (const version of ["v1.0", "beta"]) {
    for (const account of ["/me", "/users/{user-id}"]) {
      for (const depth of ["", "/childFolders/{mailFolder-id1}"]) {
        const folder = account + "/mailFolders/{mailFolder-id}" + depth;
        const imported = operation("POST", folder + "/importMime", [], version);
        assert.equal(imported?.status, "excluded");
        assert.match(imported.reason, /Do not request Mail-Advanced.ReadWrite/);
        assert.equal(operation("GET", folder + "/messages/{message-id}/$value", [], version)?.effect, "read");
      }
    }
  }
});

test("Mail proofs use named own-mailbox GETs and preserve the documented Inbox and settings paths", () => {
  assert.equal(new Set(resolutions.map(proof => proof.sourceId)).size, resolutions.length);
  for (const proof of resolutions) {
    assert.ok(proof.kind !== "excluded");
    if (proof.effect !== "read" || sharedResolutions.includes(proof) || groupResolutions.includes(proof)) continue;
    assert.equal(proof.method, "GET");
    assert.equal(proof.target, "me");
    assert.match(proof.path, /^\/me\//);
    assert.doesNotMatch(proof.scope, /Write|Send|Shared|^Notes\./);
    if (proof.kind === "alternate") {
      assert.ok(resolutions.some(row => (row.kind === "selected" || row.kind === "omission") &&
        row.transportId === proof.transportId && row.documentation === proof.documentation &&
        row.version !== proof.version && row.path === proof.path && row.scope === proof.scope &&
        row.projection === proof.projection && row.preconditions === proof.preconditions));
    }
  }
  const omissions = resolutions.filter(r => r.kind === "omission" && r.effect === "read" && r.target === "me")
    .map(r => r.sourceId);
  assert.deepEqual(omissions, [
    "v1.0:api/mailfolder-list-messagerules.md#GET /me/mailFolders/inbox/messageRules",
    "v1.0:api/messagerule-get.md#GET /me/mailFolders/inbox/messageRules/{}",
    "v1.0:api/user-get-mailboxsettings.md#GET /me/mailboxSettings/workingHours",
    "v1.0:api/user-get-mailboxsettings.md#GET /me/mailboxSettings/automaticRepliesSetting",
    "v1.0:api/mailfolder-delta.md#GET /me/mailFolders/delta",
    "v1.0:api/message-delta.md#GET /me/mailFolders/{}/messages/delta",
    "v1.0:api/note-delta.md#GET /me/notes/delta",
  ]);
  assert.deepEqual(resolutions.filter(r => r.kind === "alternate" && r.sourceId.startsWith("beta:api/")).map(r => r.sourceId),
    omissions.map(id => id.replace("v1.0:", "beta:")));
});

test("Mail changes require an independent item check except for the two fixed root creations", () => {
  const seen: string[] = [];
  for (const proof of resolutions) {
    if (proof.kind === "excluded" || proof.effect === "read" || actionResolutions.includes(proof) ||
        proof === ruleResolution || proof === copyResolution || draftResolutions.includes(proof) || filingResolutions.includes(proof)) continue;
    assert.equal(proof.effect, "write");
    assert.equal(proof.familyEffect, "write");
    assert.equal(proof.target, "me");
    assert.match(proof.path, /^\/me\//);
    assert.match(proof.scope, /^(Mail|MailboxSettings|ShortNotes)\.ReadWrite$/);
    assert.doesNotMatch(proof.path, /messageRules|send|forward|reply/i);
    assert.equal(operation(proof.method, proof.path, [proof.documentation], proof.version)?.effect, proof.familyEffect);
    assert.equal(proof.kind, "selected");
    seen.push(proof.transportId);
    if (["mail.folders.create", "mail.categories.create"].includes(proof.transportId)) {
      assert.deepEqual(proof.preflights, []);
      assert.equal(proof.method, "POST");
      continue;
    }
    assert.equal(proof.preflights?.length, 1);
    const [read] = proof.preflights ?? [];
    assert.ok(read);
    assert.equal(read.path, proof.path.replace(/\/childFolders$/, ""));
    assert.equal(read.method, "GET");
    assert.equal(read.effect, "read");
    assert.equal(read.authority, proof.transportId);
    assert.equal(read.version, proof.version);
    assert.equal(read.target, proof.target);
  }
  assert.deepEqual(seen, ["mail.folders.create", "mail.folders.createChild", "mail.folders.rename",
    "mail.categories.create", "mail.categories.recolor", "mail.notes.rename", "mail.messages.organize"]);
});

test("only named recall and unsubscribe approvals pair with the exact ordered lookup proofs", () => {
  const request = "POST /me/mailFolders/sentitems/messages/{}/recall";
  const topic = "Mail";
  const source: Source[] = [documentationSource("beta", "message-recall", ["Mail.ReadWrite"], {
    topic, subgroup: "messages", request,
  })];
  const pages = new Map([["beta:api/message-recall.md", ["Mail.ReadWrite"]]]);
  for (const [method, path, operationId, page, scope] of [
    ["GET", "/me/messages/{message-id}", "me.GetMessages", "message-get", "Mail.Read"],
    ["GET", "/me/mailFolders/{mailFolder-id}", "me.GetMailFolders", "mailfolder-get", "Mail.ReadWrite"],
    ["POST", "/users/{user-id}/messages/{message-id}/unsubscribe", "users.user.messages.message.unsubscribe",
      "message-unsubscribe", "Mail.Send"],
  ] as const) {
    source.push({ kind: "operation", id: "beta:" + operationId, topic, subgroup: "messages", scopes: [scope],
      version: "beta", method, path, documentation: [page], operationId, grouped: [], selector: path.split("/")[1] ?? "",
      unusual: false, body: false, parameters: [] });
    pages.set("beta:api/" + page + ".md", [scope]);
  }
  const selected = trustedChanges(reviewedActions, []);
  assert.deepEqual(selected.map(t => t.id), ["mail.recall", "mail.unsubscribe"]);
  verifyPrerequisites([...trustedReads(reads), ...selected]);
  const groups = families([{ ...area, rules: area.rules.filter(r =>
    ["recall", "messages", "folders", "message-actions"].includes(r.id)) }], source);
  const resolve = (proof: readonly Resolution[], entries = selected) =>
    resolveSources(groups, pages, entries, new Map([[topic, proof]]));
  assert.ok(actionResolutions.every(proof => resolutions.includes(proof)));
  const result = resolve(actionResolutions);
  assert.deepEqual(result.map(r => r.kind), ["omission", "pending", "pending", "selected"]);
  const [first, second] = actionResolutions;
  assert.ok(first && first.kind === "omission" && first.preflights && second && second.kind === "selected");
  assert.throws(() => resolve([{ ...first, preflights: first.preflights?.toReversed() }, second]));
  assert.throws(() => resolve([{ ...first, transportId: second.transportId }, second]));
  assert.throws(() => resolve(actionResolutions, trustedChanges(actions, [])));
});

test("only the three documented, separately delegated Inbox requests have shared mailbox evidence", () => {
  for (const suffix of ["", "/messages", "/messages/{}"]) {
    const path = "/users/{}/mailfolders('Inbox')" + suffix;
    const request = "GET " + path;
    const source: Source = {
      kind: "documentation", topic: "Mail", subgroup: "shared-inbox", version: "v1.0",
      id: "v1.0:concepts/outlook-share-messages-folders.md#" + request, method: "GET", request, path,
      documentation: "outlook-share-messages-folders", scopes: ["Mail.Read.Shared"],
    };
    const family = classify(area, source);
    assert.equal(family?.target, "named user mailbox / shared Inbox");
    assert.equal(family?.effect, "read");
    for (const changed of [{ scopes: ["Mail.Read"] }, { scopes: ["Calendars.Read.Shared"] }, { version: "beta" },
      { id: "unverified" }, { request: "GET /me/messages" }, { method: "POST" }]) {
      assert.equal(classify(area, { ...source, ...changed }), undefined);
    }
  }
});

test("disabling an Inbox rule binds the exact documented PATCH to a separate GET", () => {
  const proof = ruleResolution;
  assert.ok(resolutions.includes(proof));
  assert.equal(proof.kind, "omission");
  assert.equal(proof.sourceId, "v1.0:api/messagerule-update.md#PATCH /me/mailFolders/inbox/messageRules/{}");
  assert.equal(proof.familyEffect, "automate future mail");
  assert.equal(proof.scope, "MailboxSettings.ReadWrite");
  const pre = JSON.parse(proof.preconditions);
  assert.equal(pre.args.properties.isEnabled.const, false);
  assert.deepEqual(pre.fields, ["isEnabled"]);
  assert.deepEqual(pre.consumes.ruleId, { kind: "mail.rule", from: ["mail.rules.get"] });
  assert.equal(proof.preflights?.length, 1);
  const check = proof.preflights?.[0];
  assert.equal(check?.sourceId, "v1.0:api/messagerule-get.md#GET /me/mailFolders/inbox/messageRules/{}");
  assert.equal(check?.scope, "MailboxSettings.Read");
  assert.equal(check?.consumer, proof.sourceId);
});

test("delegated Inbox proofs use checked identities and Mail.Read.Shared only", () => {
  const ids: string[] = [];
  for (const proof of sharedResolutions) {
    assert.ok(resolutions.includes(proof));
    assert.equal(proof.kind, "omission");
    assert.equal(proof.target, "users");
    assert.equal(proof.scope, "Mail.Read.Shared");
    assert.equal(proof.method, "GET");
    assert.equal(proof.sourceId, "v1.0:concepts/outlook-share-messages-folders.md#GET " + proof.path);
    const pre = JSON.parse(proof.preconditions);
    assert.equal(pre.sharedMailbox, true);
    assert.deepEqual(pre.consumes.userId.from, ["mail.shared.lookup"]);
    assert.equal(pre.sharedMailboxHelpers[0].authority, "mail.shared.lookup");
    assert.equal(pre.sharedMailboxHelpers[0].scope, "User.Read.All");
    assert.equal(pre.sharedMailboxHelpers[0].consumer, proof.sourceId);
    ids.push(proof.transportId);
  }
  assert.deepEqual(ids, ["mail.shared.inbox", "mail.shared.messages", "mail.shared.message"]);
});

test("group mail proofs preserve the selected hierarchy and direct issuer on stable and beta pages", () => {
  assert.equal(groupResolutions.length, 22);
  for (const proof of groupResolutions) {
    assert.ok(proof.kind === "selected" || proof.kind === "alternate");
    assert.ok(resolutions.includes(proof));
    assert.equal(proof.method, "GET");
    assert.equal(proof.target, "groups");
    assert.equal(proof.scope, "Group-Conversation.Read.All");
    assert.equal(operation(proof.method, proof.path, [proof.documentation], proof.version)?.effect, "read");
    assert.notEqual(proof.documentation, "conversation-get");
    const { consumes, groupMailHelpers } = JSON.parse(proof.preconditions);
    assert.deepEqual(consumes.groupId, { kind: "mail.group", from: ["mail.groups.memberships"] });
    assert.equal(groupMailHelpers[0].authority, "mail.groups.memberships");
    assert.equal(groupMailHelpers[0].path, "/me/memberOf");
    assert.equal(groupMailHelpers[0].version, "v1.0");
    assert.ok(groupResolutions.some(other => other.kind !== "excluded" && other.kind !== proof.kind &&
      other.path === proof.path && other.projection === proof.projection && other.preconditions === proof.preconditions &&
      other.transportId === proof.transportId && other.documentation === proof.documentation && other.scope === proof.scope));
  }
});

test("every mail delta proof binds the reviewed projection and temporary marker policy", () => {
  assert.equal(deltaResolutions.length, 6);
  for (const proof of deltaResolutions) {
    assert.ok(proof.kind === "omission" || proof.kind === "alternate");
    assert.equal(proof.method, "GET");
    assert.equal(proof.target, "me");
    const details = JSON.parse(proof.preconditions);
    assert.equal(details.mailDeltaMarker, "series-v1");
    assert.equal(details.mailDelta, true);
    assert.ok(details.mailDeltaSelect.includes("id"));
    assert.ok(!details.mailDeltaSelect.includes("body"));
    if (proof.transportId === "mail.messages.delta") {
      assert.deepEqual(details.consumes.folderId, { kind: "mail.folder", from: ["mail.folders.get"] });
    }
  }
});

test("copy requires one own-mailbox action with independent source, alias, ancestry and preservation proofs", () => {
  const proof = copyResolution;
  assert.ok(resolutions.includes(proof));
  assert.ok(proof.kind === "selected" && proof.preflights);
  assert.equal(proof.familyEffect, "copy");
  assert.equal(operation(proof.method, proof.path, [proof.documentation], proof.version)?.effect, proof.familyEffect);
  assert.equal(proof.effect, "write");
  assert.equal(proof.method, "POST");
  assert.equal(proof.target, "me");
  assert.equal(proof.scope, "Mail.ReadWrite");
  assert.equal(proof.path, "/me/messages/{message-id}/copy");
  assert.equal(proof.sourceId, "v1.0:me.messages.message.copy");
  const [candidate] = trustedChanges([copy], []);
  assert.ok(candidate);
  assert.deepEqual(candidate.preflights.map(r => r.id), proof.preflights.map(r => r.transportId));
  assert.deepEqual(proof.preflights.map(r => r.sourceId), ["v1.0:me.GetMessages",
    "v1.0:me.GetMailFolders", "v1.0:me.GetMailFolders", "v1.0:me.GetMailFolders", "v1.0:me.GetMessages"]);
  const checks = proof.preflights.map(r => JSON.parse(r.preconditions));
  assert.deepEqual(checks.map(c => c.alias), [undefined, "msgfolderroot", "deleteditems", undefined, undefined]);
  assert.equal(checks[3].bound, 12);
  assert.equal(checks[4].after, 201);
  assert.equal(checks[4].unchanged, true);
});

test("draft actions prove every auxiliary check and never alias an immediate reply or forward", () => {
  const selected = trustedChanges(draftActions, []);
  assert.equal(selected.length, 2);
  verifyPrerequisites(selected);
  for (const transport of selected) {
    const action = draftProof(transport);
    const proof = draftResolutions.find(r => r.sourceId === action.sourceId);
    assert.ok(proof && resolutions.includes(proof) && proof.kind === "selected");
    assert.equal(proof.familyEffect, "draft");
    assert.equal(operation(proof.method, proof.path, [proof.documentation], proof.version)?.effect, "draft");
    assert.deepEqual(proof.preflights?.map(p => p.sourceId), action.checks.map(c => c.sourceId));
    assert.throws(() => draftProof({ ...transport, path: transport.path.replace("createForward", "forward")
      .replace("createReplyAll", "replyAll") }));
    for (const index of transport.preflights.keys()) {
      const preflights = transport.preflights.map((entry, i) => i !== index ? entry : { ...entry, preconditions: "{}" });
      const preconditions = JSON.stringify({ ...JSON.parse(transport.preconditions), preflights });
      assert.throws(() => draftProof({ ...transport, preconditions, preflights }));
    }
  }
  const identity: Source = { id: "v1.0:me.user.GetUser", version: "v1.0", kind: "operation", method: "GET", path: "/me",
    operationId: "me.user.GetUser", topic: "Sign-in", subgroup: "/me", documentation: ["user-get"],
    scopes: ["User.Read"], body: false, selector: "me", grouped: [], parameters: [], unusual: false };
  assert.equal(identityLookup([identity]).source, identity);
  assert.throws(() => identityLookup([identity, identity]));
  for (const patch of [{ path: "/users/{user-id}" }, { topic: "Mail" }, { scopes: ["User.Read.All"] }, { body: true }]) {
    assert.throws(() => identityLookup([{ ...identity, ...patch }]));
  }
});

test("folder changes share only a verified message target and never imply another field or a delivery", () => {
  const [first, rule] = filingResolutions;
  assert.ok(first?.kind === "selected" && first.siblings?.length === 1 && rule?.kind === "omission");
  const second = first.siblings[0]!;
  verifyFilingPair(first, second);
  assert.throws(() => verifyFilingPair(first, { ...second, transportId: first.transportId }));
  assert.deepEqual([first.familyEffect, second.familyEffect, rule.familyEffect], ["write", "write", "automate future mail"]);
  const actions = trustedChanges(filingChanges, []);
  assert.equal(actions.length, 3);
  verifyPrerequisites([...trustedReads(reads), ...actions]);
  assert.throws(() => verifyPrerequisites([...trustedReads(reads.filter(r => r.right.id !== "mail.rules.list")), ...actions]));
  for (const transport of actions) {
    const proof: Exclude<Resolution, { kind: "excluded" }> | SiblingProof | undefined = [first, second, rule].find(entry => entry.transportId === transport.id);
    const action = filingProof(transport);
    assert.ok(action && proof && action.sourceId === proof.sourceId && action.effect === proof.familyEffect);
    assert.deepEqual(proof.preflights?.map(p => p.sourceId), action.checks.map(c => c.sourceId));
    assert.throws(() => filingProof({ ...transport, path: "/me/messages/{message-id}/send" }));
    const p = JSON.parse(transport.preconditions);
    for (const patch of [{ body: { ...p.body, isEnabled: true } }, { status: 202 }, { consumes: {} },
      { guard: "unconditional" }, { requiresRights: ["mail.send"] }]) {
      assert.throws(() => filingProof({ ...transport, preconditions: JSON.stringify({ ...p, ...patch }) }));
    }
    for (const index of transport.preflights.keys()) {
      const preflights = transport.preflights.map((entry, i) => i !== index ? entry : { ...entry, preconditions: "{}" });
      assert.throws(() => filingProof({ ...transport, preflights, preconditions: JSON.stringify({ ...p, preflights }) }));
    }
  }
  const send = operation("POST", "/me/messages/{message-id}/send", ["message-send"], "v1.0");
  assert.equal(send?.effect, "send existing draft");
  assert.match(send?.reason ?? "", /exact approved draft/);
  assert.equal(resolutions.some(r => r.kind !== "excluded" && r.path.endsWith("/send")), false);
});
