import type { Grant } from "@m365mcp/broker/src/oauth.ts";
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

function label(value?: string) {
  const clean = value?.normalize("NFC").trim();
  if (clean && clean.length <= 80 && /^[\p{L}\p{M}\p{N} .,&'’()_-]+$/u.test(clean)) return clean;
}

export function profile({ identity, profileId }: Grant) {
  if (!/\S/.test(profileId)) throw new Error("Missing profile");
  const { email } = identity;
  const name = label(identity.name);
  const nickname = label(identity.nickname);
  const mailbox = email && email.length <= 254 && /^[\p{L}\p{M}\p{N}._+'-]+@[\p{L}\p{N}.-]+$/u.test(email);
  return {
    id: profileId,
    ...(name && { name }),
    ...(nickname && { nickname }),
    ...(mailbox && { email }),
  };
}
