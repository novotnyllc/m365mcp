import http from "node:http";
import https from "node:https";
import { randomUUID } from "node:crypto";
import { checkKeys, HttpError, parse } from "./http/request.ts";

export type Row = Record<string, unknown>;
export function record(value: unknown): value is Row {
  return !!value && typeof value === "object" && !Array.isArray(value);
}

// A single request, independent of client-controlled headers, routing and IDs.
// No pooled socket retries, redirects, status polling or implicit follow-up calls.
export async function invoke(
  origin: string,
  access: string,
  name: string,
  args: Row,
  signal: AbortSignal,
  status = 200,
): Promise<Row> {
  const id = randomUUID();
  const body = JSON.stringify({
    jsonrpc: "2.0",
    id,
    method: "tools/call",
    params: { name, arguments: args },
  });
  const response = await new Promise<http.IncomingMessage>((resolve, reject) => {
    const client = origin.startsWith("https:") ? https : http;
    const req = client.request(
      origin + "/mcp",
      {
        method: "POST",
        agent: false,
        signal,
        headers: {
          authorization: "Bearer " + access,
          "content-type": "application/json",
          "content-length": Buffer.byteLength(body),
          accept: "application/json, text/event-stream",
          "mcp-protocol-version": "2025-11-25",
        },
      },
      resolve,
    );
    req.on("error", reject);
    req.end(body);
  }).catch(() => {
    throw new HttpError(502);
  });
  try {
    if (response.statusCode === 429) throw new HttpError(429);
    const mime = response.headers["content-type"]?.split(";")[0]?.trim().toLowerCase();
    if (
      response.statusCode !== 200 ||
      !["application/json", "text/event-stream"].includes(mime ?? "") ||
      response.headers["content-encoding"] ||
      (response.headersDistinct["content-type"]?.length ?? 0) !== 1
    )
      throw Error();
    const parts: Buffer[] = [];
    let size = 0;
    for await (const chunk of response) {
      if ((size += chunk.length) > 1024 * 1024) throw Error();
      parts.push(chunk);
    }
    if (!response.complete || signal.aborted) throw Error();
    let text = new TextDecoder("utf-8", { fatal: true }).decode(Buffer.concat(parts));
    if (mime === "text/event-stream") {
      const event = /^(?:event: ?message\r?\n)?data: ?([^\r\n]+)\r?\n\r?\n$/.exec(text);
      if (!event) throw Error();
      text = event[1]!;
    }
    const rpc = parse(text);
    checkKeys(text);
    if (rpc?.jsonrpc !== "2.0" || rpc.id !== id || "error" in rpc || !record(rpc.result)) throw Error();
    const { content, _meta, isError } = rpc.result;
    if (_meta?.http_status === 429) throw new HttpError(429);
    if (
      _meta?.http_status !== status ||
      (isError !== undefined && isError !== false) ||
      !Array.isArray(content) ||
      content.length !== 1 ||
      content[0]?.type !== "text" ||
      typeof content[0].text !== "string"
    )
      throw Error();
    const result = parse(content[0].text);
    checkKeys(content[0].text);
    if (!record(result) || "error" in result) throw Error();
    return result;
  } catch (error) {
    throw error instanceof HttpError && error.status === 429 ? error : new HttpError(502);
  } finally {
    response.destroy();
  }
}

// The listener can ignore $select. Project again locally. Never relay opaque
// metadata, URL fields, attachments, join credentials or arbitrary extensions.
const permitted = new Set(
  (
    "id value displayName name title description subject body bodyPreview content contentType " +
    "isRead isDraft isAllDay isCancelled hasAttachments receivedDateTime sentDateTime createdDateTime " +
    "lastModifiedDateTime start end dateTime timeZone location organizer from sender toRecipients " +
    "ccRecipients emailAddress address mail userPrincipalName givenName surname jobTitle department " +
    "officeLocation businessPhones mobilePhone companyName emailAddresses parentFolderId childFolderCount " +
    "totalItemCount unreadItemCount conversationId importance categories status availability activity " +
    "dueDateTime completedDateTime reminderDateTime startDateTime endDateTime expirationDateTime " +
    "size file folder mimeType driveType parentReference driveId listId siteId tenantId userId " +
    "teamId channelId chatId role roles fields columnCount rowCount values text index " +
    "hitsContainers hits resource summary total moreResultsAvailable priority percentComplete " +
    "planId bucketId orderHint color isDefaultCalendar type code isEnabled language locale " +
    "attendees responseStatus response time durationInSeconds participantCount createdBy user " +
    "lastMessagePreview messageType onlineMeetingId"
  ).split(" "),
);
const restricted = new Set(["id", "expirationDateTime"]);
const meeting = new Set(["id", "subject", "startDateTime", "endDateTime", "displayName", "status"]);
function clean(value: unknown, keys: Set<string>, depth = 0): unknown {
  if (depth > 12) throw new HttpError(502);
  if (Array.isArray(value)) return value.map((v) => clean(v, keys, depth + 1));
  if (record(value))
    return Object.fromEntries(
      Object.entries(value)
        .filter(([key]) => keys.has(key))
        .map(([key, v]) => [key, clean(v, keys, depth + 1)]),
    );
  if (
    typeof value === "string" &&
    /(?:https?:|data:|blob:|bearer\s|[?&](?:sig|authkey|access_token|token)=)/i.test(value)
  )
    return "[link or credential omitted]";
  return value;
}

export function directResult(name: string, data: Row) {
  const keys = ["list-subscriptions", "get-subscription"].includes(name)
    ? restricted
    : name === "get-online-meeting"
      ? meeting
      : permitted;
  if (Array.isArray(data.value)) {
    if (data.value.length > 100 || !data.value.every(record)) throw new HttpError(502);
    return { value: clean(data.value, keys) };
  }
  return clean(data, keys) as Row;
}
