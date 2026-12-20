import { defineChange, type ChangeContract } from "../change.ts";

export const changes: readonly ChangeContract[] = [
  defineChange({ teamsAction: "postChat" }),
  defineChange({ teamsAction: "postChannel" }),
  defineChange({ teamsAction: "replyChannel" }),
  defineChange({ teamsAction: "quoteChat" }),
  defineChange({ teamsAction: "mentionChat" }),
  defineChange({ teamsAction: "mentionChannel" }),
  defineChange({ teamsAction: "mentionReply" }),
  defineChange({ teamsAction: "reactChat" }),
  defineChange({ teamsAction: "reactPost" }),
  defineChange({ teamsAction: "reactReply" }),
  defineChange({ teamsAction: "unreactChat" }),
  defineChange({ teamsAction: "unreactPost" }),
  defineChange({ teamsAction: "unreactReply" }),
  defineChange({ teamsAction: "forwardChat" }),
  defineChange({ teamsAction: "forwardPost" }),
  defineChange({ teamsAction: "forwardReply" }),
  defineChange({ teamsAction: "hideChat" }),
  defineChange({ teamsAction: "unhideChat" }),
];

// Separate from publishing and visibility. Only the caller’s read position changes.
export const unreadAfter = defineChange({ teamsAction: "markUnreadAfter" });
