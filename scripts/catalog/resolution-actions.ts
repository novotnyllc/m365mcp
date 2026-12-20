import assert from "node:assert/strict";
import { pageProof, titleProof } from "./resolution-content.ts";
import { calendarProof } from "./resolution-calendar.ts";
import { teamsProof } from "./resolution-teams.ts";
import type { ChangeTransport } from "./resolution.ts";

export type Lookup = { sourceId: string; scope: string; documentation: string; suffix?: string; paging?: "page" };
export type Action = { topic: string; effect: string; sourceId: string; checks: readonly Lookup[] };

const message = { sourceId: "beta:me.GetMessages", scope: "Mail.Read", documentation: "message-get" };
const folder = { sourceId: "beta:me.GetMailFolders", scope: "Mail.ReadWrite", documentation: "mailfolder-get" };
const recall = "beta:api/message-recall.md#POST /me/mailFolders/sentitems/messages/{}/recall";

// An action has a closed set of dependencies. Bind every lookup to the
// consumer, including cases where the read uses a different Graph selector.
export function actionProof(t: ChangeTransport): Action | undefined {
  const p = JSON.parse(t.preconditions);
  if (p.notesAction || t.id.startsWith("onenote.")) return pageProof(t);
  if (t.id.startsWith("sharepoint.")) return titleProof(t);
  if (p.guard === "calendar" || t.id.startsWith("calendar.")) return calendarProof(t);
  if (p.guard === "teams" || t.id.startsWith("teams.")) return teamsProof(t);
  if (t.id === "tasks.planner.postComment") {
    assert(t.version === "beta" && t.method === "POST" && t.effect === "write" && t.scope === "Tasks.ReadWrite" &&
      t.path === "/planner/tasks/{plannerTask-id}/messages" && t.documentation === "plannertask-post-messages" &&
      p.status === 201 && p.guard === "reread" && p.parentField === "parentEntityId" &&
      p.consumes?.plannerTaskId?.kind === "tasks.planner.task" && p.consumes.plannerTaskId.global === true,
    "invalid Planner comment");
    assert.deepEqual(p.fields, ["content"]);
    assert.deepEqual(JSON.parse(t.projection), { id: "id", parentEntityId: "id", mentions: [], content: "string" });
    return { topic: "Tasks", effect: "post", sourceId: "beta:planner.tasks.CreateMessages",
      checks: [{ sourceId: "beta:planner.GetTasks", documentation: "plannertask-get", scope: "Tasks.ReadWrite" }] };
  }
  if (t.id === "mail.recall" || t.id === "mail.unsubscribe") {
    assert(t.method === "POST" && t.version === "beta" && p.body === null && p.status === 202 &&
      p.consumes?.messageId?.kind === "mail.message", "invalid mail action");
    assert.deepEqual(p.consumes.messageId.from, ["mail.messages.targets"]);
    const [first, second] = t.preflights;
    assert(first && JSON.parse(first.preconditions).id === "messageId", "missing message binding");
    if (t.id === "mail.recall") {
      assert(t.path === "/me/mailFolders/sentitems/messages/{message-id}/recall" && t.documentation === "message-recall" &&
        t.effect === "write" && t.scope === "Mail.ReadWrite" && !p.ownOid && second &&
        JSON.parse(second.preconditions).id === "parentFolderId" && JSON.parse(second.projection).wellKnownName,
      "invalid recall folder binding");
      assert.deepEqual(p.requiresRights, ["mail.read"]);
      return { topic: "Mail", effect: "recall", sourceId: recall, checks: [message, { ...folder, suffix: ".folder" }] };
    }
    assert(t.path === "/users/{user-id}/messages/{message-id}/unsubscribe" && t.documentation === "message-unsubscribe" &&
      t.effect === "send" && t.scope === "Mail.Send" && p.ownOid === true, "invalid unsubscribe subject");
    assert.deepEqual(p.requiresRights, ["mail.read", "mail.send", "mail.remove"]);
    return { topic: "Mail", effect: "send and delete", sourceId: "beta:users.user.messages.message.unsubscribe", checks: [message] };
  }
}
