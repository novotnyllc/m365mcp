import { filingResolutions } from "./mail-filing.proofs.ts";
import { mailDeltaReads } from "../../../packages/graph/src/reads/mail-delta.ts";
import { copy, draftActions, recall, unsubscribe } from "../../../packages/graph/src/changes/mail-actions.ts";
import { changes, disableRule } from "../../../packages/graph/src/changes/mail.ts";
import { groupMailReads } from "../../../packages/graph/src/reads/mail-groups.ts";
import { mailPreviewReads, sharedInboxReads } from "../../../packages/graph/src/reads/mail-shared.ts";
import { folderAttachmentDetail, reads } from "../../../packages/graph/src/reads/mail.ts";
import type { Resolution } from "../resolution.ts";
import type { Area, Family, Rule, Source } from "../families.ts";

type Purpose = [task: string, effect: string, concern?: string];
type Routes = Record<string, Purpose>;
type Targets = Record<string, string>;

function list(path: string, noun: string): Routes {
  const plural = noun.endsWith("category") ? noun.slice(0, -1) + "ies" : noun + "s";
  return {
    [`GET ${path}`]: [`list ${plural}`, "read"],
    [`GET ${path}/$count`]: [`count ${plural}`, "read"],
    [`GET ${path}/{}`]: [`read ${noun}`, "read"],
  };
}

function editable(path: string, noun: string): Routes {
  return {
    ...list(path, noun),
    [`POST ${path}`]: [`create ${noun}`, "write"],
    [`PATCH ${path}/{}`]: [`edit ${noun}`, "write"],
    [`DELETE ${path}/{}`]: [`delete ${noun}`, "delete"],
  };
}

const attachments: Routes = {
  ...list("attachments", "attachment"),
  "GET attachments/{}/$value": ["read raw attachment content", "read", "Verify item, file or reference attachment and bound the bytes."],
  "POST attachments": ["add attachment", "write"],
  "POST attachments/createUploadSession": ["start attachment upload", "upload", "Bind session, parent, size and approved content."],
  "DELETE attachments/{}": ["remove attachment", "delete"],
};
const extensions = editable("extensions", "open extension");
const mentions: Routes = {
  ...list("mentions", "mention"),
  "POST mentions": ["mention a person", "notify", "Verify audience and notification behavior."],
  "DELETE mentions/{}": ["remove mention", "delete"],
};

const folders = { "mailFolders/{}/": "folder", "mailFolders/{}/childFolders/{}/": "child folder" };
const messages = {
  "messages/{}/": "message", "mailFolders/{}/messages/{}/": "folder message",
  "mailFolders/{}/childFolders/{}/messages/{}/": "child folder message",
};
const threads = { "threads/{}/": "thread", "conversations/{}/threads/{}/": "conversation thread" };
const posts = {
  "threads/{}/posts/{}/": "thread post",
  "conversations/{}/threads/{}/posts/{}/": "conversation thread post",
  "threads/{}/posts/{}/inReplyTo/": "parent of thread post",
  "conversations/{}/threads/{}/posts/{}/inReplyTo/": "parent of conversation thread post",
};
const taskFolders = { "outlook/taskFolders/{}/": "Outlook task folder",
  "outlook/taskGroups/{}/taskFolders/{}/": "grouped Outlook task folder" };
const tasks = { "outlook/tasks/{}/": "Outlook task", "outlook/taskFolders/{}/tasks/{}/": "folder task",
  "outlook/taskGroups/{}/taskFolders/{}/tasks/{}/": "grouped folder task" };

// Only request/page pairs whose pinned page includes the Outlook Tasks retirement notice.
const retiredTasks: Record<string, string> = {
  "GET taskGroups": "outlookuser-list-taskgroups",
  "POST taskGroups": "outlookuser-post-taskgroups",
  "GET taskGroups/{}": "outlooktaskgroup-get",
  "PATCH taskGroups/{}": "outlooktaskgroup-update",
  "DELETE taskGroups/{}": "outlooktaskgroup-delete",
  "GET taskGroups/{}/taskFolders": "outlooktaskgroup-list-taskfolders",
  "POST taskGroups/{}/taskFolders": "outlooktaskgroup-post-taskfolders",
  "GET taskFolders": "outlookuser-list-taskfolders",
  "POST taskFolders": "outlookuser-post-taskfolders",
  "GET taskFolders/{}": "outlooktaskfolder-get",
  "PATCH taskFolders/{}": "outlooktaskfolder-update",
  "DELETE taskFolders/{}": "outlooktaskfolder-delete",
  "GET taskFolders/{}/tasks": "outlooktaskfolder-list-tasks",
  "POST taskFolders/{}/tasks": "outlooktaskfolder-post-tasks",
  "GET tasks": "outlookuser-list-tasks",
  "POST tasks": "outlookuser-post-tasks",
  "GET tasks/{}": "outlooktask-get",
  "PATCH tasks/{}": "outlooktask-update",
  "DELETE tasks/{}": "outlooktask-delete",
  "POST tasks/{}/complete": "outlooktask-complete",
  "GET tasks/{}/attachments": "outlooktask-list-attachments",
  "POST tasks/{}/attachments": "outlooktask-post-attachments",
};

function decide(row: Source, purpose: Purpose, target: string, path: string, named: boolean): Family {
  const [task, effect, concern] = purpose;
  const result = { task, target, effect };
  if (row.kind === "documentation" && (path === "notes" || path === "notes/{}")) {
    if (row.documentation.startsWith("opentypeextension-")) result.task += " with open extensions";
    if (row.documentation.startsWith("singlevaluelegacyextendedproperty-")) result.task += " with single-value extended properties";
    if (row.documentation.startsWith("multivaluelegacyextendedproperty-")) result.task += " with multi-value extended properties";
  }
  const pages = row.kind === "documentation" ? [row.documentation] : row.documentation;
  const legacy = path.startsWith("outlook/task");
  if (row.version === "beta") {
    const item = path.slice("outlook/".length).replace(/^taskGroups\/\{\}\/taskFolders\/\{\}/, "taskFolders/{}");
    const evidence = legacy && retiredTasks[row.method + " " + item];
    if (evidence && pages.includes(evidence)) return { ...result, status: "excluded", evidence,
      reason: "Microsoft retired this Outlook Tasks API on 2022-08-20. Review To Do independently." };
    const junk = path.endsWith("/markAsJunk") ? "message-markasjunk" : "message-markasnotjunk";
    if (/\/markAs(Not)?Junk$/.test(path) && pages.includes(junk)) return {
      ...result, status: "excluded", evidence: junk,
      reason: "Microsoft retired this junk action on 2025-12-30. Review reportMessage separately.",
    };
  }
  if (path.endsWith("/importMime")) return { ...result, status: "excluded",
    evidence: "https://learn.microsoft.com/en-us/graph/api/mailfolder-importmime?view=graph-rest-beta&preserve-view=true",
    reason: "Defer direct non-draft MIME import. Do not request Mail-Advanced.ReadWrite for it." };

  const reasons = [
    concern,
    legacy && "Reconcile this variant with Outlook Tasks retirement before selection.",
    path.startsWith("notes") && "Verify ShortNotes.Read or ShortNotes.ReadWrite separately from OneNote.",
    path.includes("/event/") && "Verify calendar authority and cancellation effects independently of the source message.",
    path.includes("/mentions") && pages.includes("message-delete") && "A message deletion reference cannot prove mention deletion.",
    named && "Verify the named user and delegated access. Do not infer shared rights or sender authority.",
    named && (path.startsWith("mailFolders/") || path.startsWith("messages/") || path === "messages") &&
      "Check mailbox ACLs and applicable Mail.Read.Shared or Mail.ReadWrite.Shared rights separately.",
    (effect === "send" || effect === "send existing draft") && named &&
      "For another sender verify Mail.Send.Shared and actual Send As or Send on Behalf rights.",
    path.startsWith("mailFolders/") && path.includes("/messageRules") && "Confirm Inbox scope and MailboxSettings permission.",
    target.startsWith("Microsoft 365 group") && "Check group membership and operation-specific conversation rights.",
    row.kind === "documentation" && "Documentation gap. Verify the exact request and parameters before mapping.",
    !row.scopes.length && "Delegated scope evidence missing for this route.",
    pages.length > 1 && "Resolve the resource subtype and field-specific permissions across the matched pages.",
  ];
  return { ...result, status: "review", reason: reasons.filter(Boolean).join(" ") || undefined };
}

// Strip placeholder spelling only for review. The compiler retains every original method, path and input.
function rule(id: string, prefixes: Targets, routes: Routes, group = false): Rule {
  return { id, classify(row) {
    if (!row.method || !row.path) return;
    if (row.version !== "beta" && row.version !== "v1.0") return;
    const match = /^\/(me|users\/\{\}|groups\/\{\})\/(.+)$/.exec(row.path.replace(/\{[\w-]*\}/g, "{}"));
    const path = match?.[2];
    if (!path || group !== (match?.[1] === "groups/{}")) return;
    if (row.version !== "beta" && /\/(recall|unsubscribe|updateAllMessagesReadState|markAsJunk|markAsNotJunk|operations|userConfigurations|mentions)(?:\/|$)/.test(path)) return;
    const named = match?.[1] === "users/{}";
    const mailbox = group ? "Microsoft 365 group mailbox" : named ? "named user mailbox" : "own mailbox";
    for (const [prefix, context] of Object.entries(prefixes)) {
      if (!path.startsWith(prefix)) continue;
      const purpose = routes[row.method + " " + path.slice(prefix.length)];
      if (purpose) return decide(row, purpose, context ? mailbox + " / " + context : mailbox, path, named);
    }
  } };
}

const root = { "": "" };
const folderContents = { ...root, ...folders };
const inbox = "Verify Inbox targeting. Rule actions can redirect, forward or delete future mail.";
const draft = "Separate draft-only recipients and body from read state, categories and flags. Bind the version.";
const delivery = "Bind sender, recipients, payload and source version. Do not replay uncertain delivery.";
const status = "Verify Mail.Read and validate the status location, mailbox, folder and operation ID before polling.";

const sharedInbox = "/users/{}/mailfolders('Inbox')";
const delegatedReads = new Map([
  [sharedInbox, "read delegated Inbox details"],
  [sharedInbox + "/messages", "list delegated Inbox messages"],
  [sharedInbox + "/messages/{}", "read a delegated Inbox message"],
]);

export const area: Area = { topic: "Mail", rules: [
  { id: "shared-inbox", classify(row) {
    if (row.kind !== "documentation" || row.version !== "v1.0" || row.method !== "GET" || !row.path ||
        row.subgroup !== "shared-inbox" || row.documentation !== "outlook-share-messages-folders" ||
        row.request !== "GET " + row.path || row.id !== "v1.0:concepts/outlook-share-messages-folders.md#" + row.request ||
        row.scopes.length !== 1 || row.scopes[0] !== "Mail.Read.Shared") return;
    const task = delegatedReads.get(row.path);
    if (task) return { task, effect: "read", target: "named user mailbox / shared Inbox", status: "review",
      reason: "Verify a current organization member other than the signed-in user and require delegated access to that Inbox." };
  } },
  rule("mailbox", root, {
    "POST sendMail": ["send a new message", "send", "Verify Mail.Send. " + delivery],
    "POST getMailTips": ["look up recipient mail tips", "read"],
    "POST translateExchangeIds": ["translate Exchange item IDs", "read", "Bind every ID to one mailbox and verify source and destination formats."],
    "GET inferenceClassification": ["read focused inbox classification", "read"],
    "PATCH inferenceClassification": ["edit focused inbox classification", "write"],
    ...editable("inferenceClassification/overrides", "sender classification override"),
    "GET mailboxSettings": ["read mailbox settings", "read"],
    "PATCH mailboxSettings": ["change mailbox settings", "write and potentially notify", "Separate automatic replies and delegate delivery from formatting preferences."],
    "GET outlook": ["read Outlook user settings", "read"],
    ...editable("outlook/masterCategories", "Outlook master category"),
    "GET outlook/supportedLanguages()": ["list supported Outlook languages", "read"],
    "GET outlook/supportedLanguages": ["list supported Outlook languages", "read"],
    "GET outlook/supportedTimeZones()": ["list supported Outlook time zones", "read"],
    "GET outlook/supportedTimeZones": ["list supported Outlook time zones", "read"],
    "GET outlook/supportedTimeZones(TimeZoneStandard='{}')": ["list time zones by standard", "read"],
    "GET outlook/supportedTimeZones(TimeZoneStandard=microsoft.graph.timeZoneStandard'{}')": ["list time zones by standard", "read"],
  }),
  rule("settings", { "mailboxSettings/": "mailbox preferences" }, {
    "GET automaticRepliesSetting": ["read automatic reply settings", "read"],
    "GET dateFormat": ["read date format", "read"],
    "GET delegateMeetingMessageDeliveryOptions": ["read delegate meeting mail delivery", "read"],
    "GET language": ["read mailbox language", "read"],
    "GET timeFormat": ["read time format", "read"],
    "GET timeZone": ["read mailbox time zone", "read"],
    "GET userPurpose": ["read mailbox purpose", "read"],
    "GET workingHours": ["read working hours", "read"],
  }),
  rule("folders", root, {
    ...editable("mailFolders", "mail folder"),
    "DELETE mailFolders/{}": ["delete a folder and its contents", "bulk delete"],
    "GET mailFolders/": ["list mail folders", "read"],
    "GET mailFolders/delta": ["track mail folder changes", "read"],
    "GET mailFolders/delta()": ["track mail folder changes", "read"],
    ...editable("mailFolders/{}/childFolders", "child mail folder"),
    "DELETE mailFolders/{}/childFolders/{}": ["delete a child folder and its contents", "bulk delete"],
    "GET mailFolders/{}/childFolders/delta()": ["track child folder changes", "read"],
    "GET mailfolders/{}/messages/delta": ["track folder message changes", "read", "Check documented folder path casing."],
  }),
  rule("folder-actions", folders, {
    "POST move": ["move a folder and its contents", "bulk move"],
    "POST copy": ["copy a folder and its contents", "bulk copy"],
    "POST permanentDelete": ["permanently delete folder and contents", "bulk permanent delete"],
    "POST importMime": ["import an existing MIME message", "import"],
    "POST updateAllMessagesReadState": ["change read state for every message in a folder", "bulk write",
      "Verify Mail.ReadWrite for the bulk change. Approve the folder at processing time. A 202 is acceptance only. " + status],
    ...list("operations", "folder operation"),
    "GET operations/{}": ["check folder operation status", "read", status],
    ...editable("userConfigurations", "folder user configuration"),
  }),
  rule("inbox-rules", { ...folders, "mailFolders/inbox/": "Inbox" }, {
    ...list("messageRules", "Inbox rule"),
    "POST messageRules": ["create an Inbox rule", "automate future mail", inbox],
    "PATCH messageRules/{}": ["change an Inbox rule", "automate future mail", inbox],
    "DELETE messageRules/{}": ["delete an Inbox rule", "delete"],
  }),
  rule("messages", folderContents, {
    ...list("messages", "message"),
    "GET messages/{}": ["read message", "read", "Separate Mail.ReadBasic fields from full body, attachments and extended properties."],
    "GET messages/delta()": ["track message changes", "read"],
    "GET messages/delta": ["track message changes", "read"],
    "POST messages": ["create an unsent message draft", "draft"],
    "PATCH messages/{}": ["edit message fields", "write", draft],
    "DELETE messages/{}": ["delete message", "delete"],
  }),
  rule("message-actions", messages, {
    ...attachments, ...extensions, ...mentions,
    "GET $value": ["read raw MIME message", "read"],
    "PUT $value": ["replace raw message content", "overwrite", "Verify whether raw replacement is supported and what it can change."],
    "DELETE $value": ["remove raw message content", "delete", "Verify whether the message itself would be removed."],
    "POST createForward": ["draft a forward", "draft"],
    "POST createReply": ["draft a reply", "draft"],
    "POST createReplyAll": ["draft a reply to all", "draft"],
    "POST forward": ["forward a message immediately", "send", delivery],
    "POST reply": ["reply immediately", "send", delivery],
    "POST replyAll": ["reply to all immediately", "send", delivery],
    // message-send documents a bodyless action and a 202 acknowledgment. A preceding
    // GET cannot bind the recipients, body or attachments at dispatch. The documented
    // contract lacks a version condition, so never substitute this for a reviewed send.
    "POST send": ["send a mutable existing draft", "send existing draft", "Withhold unless the exact approved draft can be guaranteed at dispatch."],
    "POST copy": ["copy a message to a folder", "copy"],
    "POST move": ["move a message to a folder", "move"],
    "POST permanentDelete": ["permanently delete a message", "permanent delete"],
    "POST markAsJunk": ["block sender and optionally move to Junk", "block and move", "Check the retired junk action against this variant."],
    "POST markAsNotJunk": ["unblock sender and optionally return to Inbox", "unblock and move", "Check the retired junk action against this variant."],
    "POST reportMessage": ["report junk, phishing or a false positive", "report and optionally move",
      "Pin the report action and movement request. Verify Mail.ReadWrite separately from sender blocking."],
    "POST unsubscribe": ["unsubscribe by email and move message to Deleted Items", "send and delete",
      "Require Mail.Send plus read and removal rights. Recheck one mailto command and source version. Never open a supplied URL. A 202 confirms only acceptance."],
  }),
  rule("recall", { "mailFolders/sentitems/messages/{}/": "Sent Items message" }, {
    "POST recall": ["request message recall", "recall", "Verify Mail.ReadWrite and bind the original sent message. A 202 does not confirm removal from recipient mailboxes."],
  }),
  rule("attachment-gaps", { "mailFolders/{}/childFolders/{}/.../messages/{}/": "nested folder message" }, {
    "GET attachments/{}": ["resolve nested attachment read", "read", "Reconcile the ellipsis and collection versus item request."],
    "GET attachments/{}/$value": ["read nested attachment bytes", "read", "Reconcile the path ellipsis before use."],
    "DELETE attachments/{}": ["remove nested attachment", "delete"],
    "POST attachments/{}": ["resolve nested attachment creation", "write", "Reconcile the item ID on a documented collection write."],
  }),
  rule("child-attachment-post", { "mailFolders/{}/childFolders/{}/messages/{}/": "child folder message" }, {
    "POST attachments/{}": ["resolve child folder attachment creation", "write", "Reconcile the item ID on a documented collection write."],
  }),
  rule("calendar-links", { "messages/{}/event/": "event linked from a message" }, {
    "POST permanentDelete": ["permanently delete the associated event", "permanent delete"],
    "POST instances/{}/permanentDelete": ["permanently delete an event instance", "permanent delete"],
    "POST exceptionOccurrences/{}/permanentDelete": ["permanently delete an event exception", "permanent delete"],
  }),
  rule("outlook-notes", root, {
    ...editable("notes", "Outlook short note"),
    "GET notes/delta": ["track Outlook short note changes", "read"],
    "GET notes/delta()": ["track Outlook short note changes", "read"],
  }),
  rule("note-content", { "notes/{}/": "Outlook short note" }, { ...attachments, ...extensions }),
  rule("group-conversations", root, {
    ...list("conversations", "group conversation"),
    "POST conversations": ["start a group conversation with a post", "post and notify"],
    "DELETE conversations/{}": ["delete a group conversation and its threads", "bulk delete"],
  }, true),
  rule("group-threads", { ...root, "conversations/{}/": "conversation" }, {
    ...list("threads", "conversation thread"),
    "POST threads": ["start a group thread with a post", "post and notify"],
    "PATCH threads/{}": ["edit a group thread", "write"],
    "DELETE threads/{}": ["delete a group thread and posts", "bulk delete"],
  }, true),
  rule("group-posts", threads, {
    ...list("posts", "group post"),
    "PATCH posts/{}": ["edit a group post", "write"],
    "GET posts/{}/inReplyTo": ["read the parent group post", "read"],
    "POST reply": ["reply to a group thread", "post and notify"],
  }, true),
  rule("group-post-actions", posts, {
    ...attachments, ...extensions, ...mentions,
    "POST forward": ["forward a group post to recipients", "send", delivery],
    "POST reply": ["reply to a group post", "post and notify"],
  }, true),
  rule("legacy-task-containers", root, {
    ...editable("outlook/taskGroups", "Outlook task group"),
    ...editable("outlook/taskFolders", "Outlook task folder"),
    ...editable("outlook/taskGroups/{}/taskFolders", "grouped Outlook task folder"),
  }),
  rule("legacy-task-folders", taskFolders, { "POST permanentDelete": ["permanently delete an Outlook task folder", "permanent delete"] }),
  rule("legacy-tasks", { "outlook/": "Outlook task list", ...taskFolders }, editable("tasks", "Outlook task")),
  rule("legacy-task-actions", tasks, {
    ...attachments,
    "POST complete": ["complete an Outlook task", "write"],
    "POST permanentDelete": ["permanently delete an Outlook task", "permanent delete"],
  }),
] };

// Bind the exact projected signature to each reviewed source. No continuation or retry can switch versions.
function select(op: string, sourceId: string, reason: string, alternate?: string): Resolution[] {
  const transport = [...reads, folderAttachmentDetail, ...sharedInboxReads, ...groupMailReads, ...mailDeltaReads].find(entry => entry.operation.op === op)?.transport;
  if (!transport) throw new Error("Missing mail read " + op);
  const { id: transportId, operationId, ...candidate } = transport;
  const omission = sourceId === operationId;
  if (!omission && sourceId !== candidate.version + ":" + operationId) throw new Error("Mail selection drift " + op);
  const path = omission ? candidate.path.replace(/\{[\w-]+\}/g, "{}") : candidate.path;
  const proof = { ...candidate, path, transportId, reason };
  const result: Resolution[] = [{ ...proof, sourceId, kind: omission ? "omission" : "selected" }];
  if (alternate) {
    if (candidate.version !== "v1.0" || alternate !== sourceId.replace(/^v1\.0:/, "beta:")) throw new Error("Mail alternate drift " + op);
    result.push({ ...proof, version: "beta", sourceId: alternate, kind: "alternate" });
  }
  return result;
}

function change(op: string, sourceId: string, reason: string, review?: [sourceId: string, reason: string]): Resolution[] {
  const entry = changes.find(item => item.operation.op === op);
  if (!entry || entry.preflights.length !== (review ? 1 : 0)) throw new Error("Missing mail change " + op);
  const { id: transportId, operationId, ...candidate } = entry.transport;
  if (sourceId !== candidate.version + ":" + operationId) throw new Error("Mail change drift " + op);
  const preflights = entry.preflights.map(({ id, ...read }) => {
    if (!review || read.version + ":" + read.operationId !== review[0]) throw new Error("Mail preflight drift " + op);
    return { ...read, sourceId: review[0], reason: review[1], transportId: id };
  });
  return [{ ...candidate, transportId, reason, familyEffect: "write", sourceId, kind: "selected", preflights }];
}

const mailboxResolutions: readonly Resolution[] = [
  ...select("mail.notes.list", "v1.0:me.ListNotes",
    "Stable metadata and the Notes reference support paged title and timestamp selection. Beta has no matching operation."),
  ...select("mail.notes.get", "v1.0:me.GetNotes",
    "Stable metadata supports one ShortNotes item and its category and attachment flags without fetching content."),
  ...select("mail.notes.attachments", "v1.0:me.notes.ListAttachments",
    "Stable note metadata has an explicit Notes attachment route. Select attachment metadata only and omit the undocumented $top."),
  ...select("mail.categories.list", "v1.0:me.outlook.ListMasterCategories",
    "Both versions page the same master category IDs, names and colors for this mailbox under MailboxSettings.Read.",
    "beta:me.outlook.ListMasterCategories"),
  ...select("mail.categories.get", "v1.0:me.outlook.GetMasterCategories",
    "Both versions bind the same mailbox category ID and return the same name and color under MailboxSettings.Read.",
    "beta:me.outlook.GetMasterCategories"),
  ...select("mail.rules.list", "v1.0:api/mailfolder-list-messagerules.md#GET /me/mailFolders/inbox/messageRules",
    "Both references fix the folder to Inbox and support paging rule state without conditions or forwarding targets.",
    "beta:api/mailfolder-list-messagerules.md#GET /me/mailFolders/inbox/messageRules"),
  ...select("mail.rules.get", "v1.0:api/messagerule-get.md#GET /me/mailFolders/inbox/messageRules/{}",
    "Both Inbox-only references bind one rule and expose its enabled, read-only and error state.",
    "beta:api/messagerule-get.md#GET /me/mailFolders/inbox/messageRules/{}"),
  ...select("mail.attachments.list", "v1.0:me.messages.ListAttachments",
    "Both versions page the same base attachment metadata for one message under Mail.Read without content or expansion.",
    "beta:me.messages.ListAttachments"),
  ...select("mail.attachments.get", "v1.0:me.messages.GetAttachments",
    "The delegated message row grants Mail.Read for both versions. Bind one listed attachment to its message and select metadata only.",
    "beta:me.messages.GetAttachments"),
  ...select("mail.attachments.inFolder", "v1.0:me.mailFolders.messages.ListAttachments",
    "Both Mail.Read routes support the same folder and message, $top and id, name, contentType, size and isInline. " +
    "Keep the v1.0 message ID and parentFolderId checks around every page.",
    "beta:me.mailFolders.messages.ListAttachments"),
  ...select("mail.attachments.folderDetail", "v1.0:me.mailFolders.messages.GetAttachments",
    "Both message rows grant Mail.Read for the exact nested attachment. Select the same base metadata and last modification time. " +
    "Bind all three references and retain both v1.0 parent checks. Never expand an item or fetch its contents.",
    "beta:me.mailFolders.messages.GetAttachments"),
  ...select("mail.folders.get", "beta:me.GetMailFolders",
    "Only beta exposes wellKnownName to identify a default folder independently of its localized display name."),
  ...select("mail.folders.operations", "beta:me.mailFolders.ListOperations",
    "Only beta exposes the folder operation list. Omit OData options per the page and retain only operation IDs and states."),
  ...select("mail.folders.operation", "beta:me.mailFolders.GetOperations",
    "Only beta documents this status lookup. Check both folder and operation references, omit query options and never follow resourceLocation."),
  ...select("mail.folders.message", "v1.0:me.mailFolders.GetMessages",
    "Both versions support the same message and folder bindings and basic message fields with Mail.ReadBasic.",
    "beta:me.mailFolders.GetMessages"),
  ...select("mail.messages.status", "beta:me.GetMessages",
    "Only beta includes unsubscribeEnabled alongside message state. Do not expose header commands or perform unsubscribe."),
  ...select("mail.focused.overrides", "v1.0:me.inferenceClassification.ListOverrides",
    "Both versions provide the same sender classifications under Mail.Read, with $select and $top in both metadata definitions.",
    "beta:me.inferenceClassification.ListOverrides"),
  ...select("mail.settings.locale", "v1.0:me.GetMailboxSettings",
    "Both versions expose the same locale, time zone and formats on the signed-in mailbox with MailboxSettings.Read.",
    "beta:me.GetMailboxSettings"),
  ...select("mail.settings.hours", "v1.0:api/user-get-mailboxsettings.md#GET /me/mailboxSettings/workingHours",
    "Both references show the working hours object on this exact request without query parameters. Keep the time zone name only.",
    "beta:api/user-get-mailboxsettings.md#GET /me/mailboxSettings/workingHours"),
  ...select("mail.settings.replies", "v1.0:api/user-get-mailboxsettings.md#GET /me/mailboxSettings/automaticRepliesSetting",
    "Both references return automatic reply status and schedule on the same queryless GET. Discard internal and external reply text.",
    "beta:api/user-get-mailboxsettings.md#GET /me/mailboxSettings/automaticRepliesSetting"),
  ...select("mail.folders.targets", "beta:me.ListMailFolders",
    "Beta adds localized folder identification through wellKnownName. Return protected references for the reviewed folder only."),
  ...select("mail.folders.childTargets", "beta:me.mailFolders.ListChildFolders",
    "Beta adds wellKnownName. Verify each parentFolderId and return a protected reference to the child."),
  ...select("mail.folders.messages", "beta:me.mailFolders.ListMessages",
    "Use the beta folder detail reference and verify parentFolderId for each new message reference. The stable core list stays separate."),
  ...select("mail.messages.targets", "beta:me.ListMessages",
    "Pair the pending beta list with its same-version metadata review. Expose flags and category labels with protected IDs only."),
  ...change("mail.folders.create", "v1.0:me.CreateMailFolders",
    "Create one visible top-level mail folder by display name. No search filters or extended properties."),
  ...change("mail.folders.createChild", "beta:me.mailFolders.CreateChildFolders",
    "Use the protected beta folder target and verify parentFolderId on a 201. The inconsistent 200 example remains uncertain.",
    ["beta:me.GetMailFolders", "Read the exact parent name under Mail.ReadWrite before creating one visible subfolder."]),
  ...change("mail.folders.rename", "beta:me.UpdateMailFolders",
    "Use the protected beta folder and change only displayName after a final check. No search criteria or folder contents.",
    ["beta:me.GetMailFolders", "Read the same folder name and ID under Mail.ReadWrite before the rename."]),
  ...change("mail.categories.create", "v1.0:me.outlook.CreateMasterCategories",
    "Create one named category with a preset color in the signed-in mailbox and verify the returned category."),
  ...change("mail.categories.recolor", "v1.0:me.outlook.UpdateMasterCategories",
    "Update the color of one protected category. Changing the name is unsupported.",
    ["v1.0:me.outlook.GetMasterCategories", "Verify the name and old color separately with MailboxSettings.Read."]),
  ...change("mail.notes.rename", "v1.0:me.UpdateNotes",
    "Change one Outlook note subject using ShortNotes.ReadWrite. Exclude the body, categories and extensions.",
    ["v1.0:me.GetNotes", "Verify the note ID and title with the documented ShortNotes.ReadWrite read permission."]),
  ...change("mail.messages.organize", "beta:me.UpdateMessages",
    "Keep the stable draft edit separate. The beta message update changes only supplied categories or follow-up state.",
    ["beta:me.GetMessages", "Read the subject and current message metadata using Mail.Read before the bounded update."]),
];

// The two actions have different side effects and lookup requirements. Keep
// their evidence separate from the ordinary property changes and from bulk.
function actionLookup(action: typeof recall, index: number, sourceId: string, reason: string) {
  const read = action.preflights[index];
  if (!read || sourceId !== read.version + ":" + read.operationId) throw new Error("Unexpected mail action lookup");
  return { ...read, sourceId, reason, transportId: read.id };
}

export const draftResolutions: readonly Resolution[] = draftActions.map(action => ({
  ...action.transport, kind: "selected", sourceId: "v1.0:" + action.transport.operationId,
  familyEffect: "draft", transportId: action.transport.id,
  reason: "One native draft action with explicit addresses and full quoted text. No send, attachment transfer or fallback.",
  preflights: [
    actionLookup(action, 0, "v1.0:me.user.GetUser", "Verify the signed-in object ID and primary mail address for this review only."),
    actionLookup(action, 1, "v1.0:me.GetMailFolders", "Resolve the documented Drafts folder independently of its display name."),
    actionLookup(action, 2, "v1.0:me.GetMessages", "Verify the current conversation, sender, reply address, visible recipients and text."),
    actionLookup(action, 3, "v1.0:me.messages.ListAttachments", "Require no source attachments, including inline content."),
    actionLookup(action, 4, "v1.0:me.GetMessages", "Verify the new draft, thread, version, addresses and exact plain text after creation."),
    actionLookup(action, 5, "v1.0:me.messages.ListAttachments", "Require an empty attachment collection on the saved draft."),
    actionLookup(action, 6, "v1.0:me.GetMessages", "Check the reviewed original did not change during creation."),
  ],
}));

export const copyResolution: Resolution = {
  ...copy.transport, sourceId: "v1.0:me.messages.message.copy", kind: "selected",
  familyEffect: "copy", transportId: "mail.copy",
  reason: "Accept only a returned copy ID with matching metadata in the selected folder and an unchanged source version. No verification of the body or attachment contents.",
  preflights: [
    actionLookup(copy, 0, "v1.0:me.GetMessages", "Review the original, sender, attachment indicator and change key before copying."),
    actionLookup(copy, 1, "v1.0:me.GetMailFolders", "Resolve the documented msgfolderroot alias for both folder paths."),
    actionLookup(copy, 2, "v1.0:me.GetMailFolders", "Resolve deleteditems independently of localized names and exclude that subtree as a destination."),
    actionLookup(copy, 3, "v1.0:me.GetMailFolders", "Verify both visible paths with at most twelve distinct folder lookups."),
    actionLookup(copy, 4, "v1.0:me.GetMessages", "Only after a matching 201 receipt, verify the source remains in place at its reviewed version."),
  ],
};

export const actionResolutions: readonly Resolution[] = [
  {
    ...recall.transport, sourceId: "beta:api/message-recall.md#POST /me/mailFolders/sentitems/messages/{}/recall",
    path: "/me/mailFolders/sentitems/messages/{}/recall", kind: "omission", familyEffect: "recall",
    transportId: "mail.recall", reason: "The documented Sent Items action takes no body. A 202 only acknowledges submission.",
    preflights: [
      actionLookup(recall, 0, "beta:me.GetMessages", "Bind the original message, version, sender and every recipient group."),
      actionLookup(recall, 1, "beta:me.GetMailFolders", "Resolve that parent ID to the well-known Sent Items folder."),
    ],
  },
  {
    ...unsubscribe.transport, sourceId: "beta:users.user.messages.message.unsubscribe", kind: "selected",
    familyEffect: "send and delete", transportId: "mail.unsubscribe",
    reason: "Only the authenticated user's object ID can bind the named user path. Require mail read, send and removal choices.",
    preflights: [
      actionLookup(unsubscribe, 0, "beta:me.GetMessages",
        "Require one matching mailto command in the original header and parsed unsubscribe data on the signed-in mailbox."),
    ],
  },
];

function disableProof(): Resolution {
  const { operationId: sourceId, id: transportId, ...patch } = disableRule.transport;
  const [check] = disableRule.preflights;
  if (!check || disableRule.preflights.length !== 1) throw new Error("Missing Inbox rule check");
  const { id, ...read } = check;
  const path = "/me/mailFolders/inbox/messageRules/{}";
  return {
    ...patch, kind: "omission", sourceId, path, transportId, familyEffect: "automate future mail",
    reason: "Allow only disabling an enabled Inbox rule. Do not create, reorder, redirect or enable any rule.",
    preflights: [{ ...read, path, sourceId: read.operationId, transportId: id,
      reason: "Confirm the selected Inbox rule name and current enabled state before turning it off." }],
  };
}
export const ruleResolution = disableProof();

const sharedProof = "v1.0:concepts/outlook-share-messages-folders.md#GET " + sharedInbox;
function delegatedDetails(): Resolution {
  const sourceId = sharedProof + "/messages/{}";
  const [primary] = select("mail.shared.message", sourceId,
    "Check the exact member, Inbox and listed message. A message attachment indicator does not grant access to attachments.");
  const preview = mailPreviewReads[0]?.transport;
  if (primary?.kind !== "omission" || !preview || preview.operationId !== sourceId || mailPreviewReads.length !== 1) {
    throw new Error("Missing delegated Inbox detail or preview");
  }
  return { ...primary, siblings: [{ ...preview, sourceId, path: primary.path, kind: "omission", transportId: preview.id,
    reason: "Read the From and sender addresses, received time and at most 255 characters of plain text from the selected non-draft message under separate authority." }] };
}

export const sharedResolutions: readonly Resolution[] = [
  ...select("mail.shared.inbox", sharedProof,
    "Use the selected member's documented Inbox only. Check current membership and require delegated Inbox access separately."),
  ...select("mail.shared.messages", sharedProof + "/messages",
    "Bind each message to the selected member and Inbox. Select subjects, categories and follow-up flags without message bodies."),
  delegatedDetails(),
];

// Each nested chain has its own bound selectors. Do not equate a group-wide
// thread with a thread reached through a particular conversation.
const groupPairs = [
  ["conversations", "groups.ListConversations", "Select topic, latest delivery and attachment flag. Omit top."],
  ["threads", "groups.ListThreads", "Page the joined group's threads by topic, delivery and attachment status."],
  ["thread", "groups.GetThreads", "Verify one group thread and its lock state."],
  ["posts", "groups.threads.ListPosts", "Select only post metadata and match the original thread. Omit top."],
  ["post", "groups.threads.GetPosts", "Match the group thread and post before returning dates and categories."],
  ["attachments", "groups.threads.posts.ListAttachments", "Keep the group, thread and listed post. Select base attachment metadata only."],
  ["conversationThreads", "groups.conversations.ListThreads", "Select thread metadata for one conversation. Omit top."],
  ["conversationThread", "groups.conversations.GetThreads", "Verify one thread from the selected conversation and return its lock state."],
  ["conversationPosts", "groups.conversations.threads.ListPosts", "Verify thread and conversation on every listed post. Omit top."],
  ["conversationPost", "groups.conversations.threads.GetPosts", "Verify conversation, thread and post before returning dates and categories."],
  ["conversationAttachments", "groups.conversations.threads.posts.ListAttachments", "Keep all four selectors from the verified post chain. Select only attachment metadata."],
] as const;

export const groupResolutions = groupPairs.flatMap(([op, operation, detail]) => select(
  "mail.groups." + op, "v1.0:" + operation,
  "Both references document the same delegated group GET. Require direct Unified membership before and after each stable request. " + detail,
  "beta:" + operation,
));

// Both versions document these precise requests, permissions and token phases.
// A delta token may only resume its original route, version and projection.
export const deltaResolutions = [
  ...select("mail.folders.delta", "v1.0:api/mailfolder-delta.md#GET /me/mailFolders/delta",
    "Track names and hierarchy with Mail.ReadBasic, $select and bounded Prefer page size.",
    "beta:api/mailfolder-delta.md#GET /me/mailFolders/delta"),
  ...select("mail.messages.delta", "v1.0:api/message-delta.md#GET /me/mailFolders/{}/messages/delta",
    "Track subject and read/draft status with Mail.ReadBasic for one previously verified folder. Removal includes moves.",
    "beta:api/message-delta.md#GET /me/mailFolders/{}/messages/delta"),
  ...select("mail.notes.delta", "v1.0:api/note-delta.md#GET /me/notes/delta",
    "Track Outlook note titles and modification dates with ShortNotes.Read. No body or OneNote access.",
    "beta:api/note-delta.md#GET /me/notes/delta"),
];

export const resolutions: readonly Resolution[] = [
  ...mailboxResolutions, ...actionResolutions, ruleResolution, ...sharedResolutions, ...groupResolutions,
  ...deltaResolutions, copyResolution, ...draftResolutions,
  ...filingResolutions,
];
