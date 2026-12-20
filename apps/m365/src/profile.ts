import type { Grant } from "@m365mcp/broker/src/oauth.ts";
import { profileLabels } from "@m365mcp/graph/src/profile.ts";
import type { Tool } from "@modelcontextprotocol/sdk/types.js";

const string = { type: "string" };
export const readOnly = { readOnlyHint: true, destructiveHint: false, idempotentHint: true, openWorldHint: false };

export const getMe = {
  name: "get_me",
  description: "Identify the signed-in Microsoft 365 account.",
  inputSchema: { type: "object", properties: {}, additionalProperties: false },
  outputSchema: {
    type: "object",
    properties: { id: { type: "string", minLength: 1, pattern: "\\S" }, name: string, email: string, nickname: string },
    required: ["id"],
    additionalProperties: false,
  },
  annotations: readOnly,
  _meta: { "openai/profile": true },
} satisfies Tool;

export function profile({ identity, profileId }: Grant) {
  if (!/\S/.test(profileId)) throw new Error("Missing profile");
  return { id: profileId, ...profileLabels(identity) };
}
