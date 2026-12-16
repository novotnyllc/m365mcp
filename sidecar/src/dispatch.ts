import { operationFor, revision, type Operation } from "./catalog.ts";
import { decode, digest, encode } from "./crypto/tokens.ts";
import type { Execute } from "./http/compact.ts";
import { within } from "./http/deadline.ts";
import { HttpError } from "./http/request.ts";
import type { Runtime } from "./http/server.ts";
import { directResult, directSelect, invoke, record, type Row } from "./listener.ts";
import { resolveSelection } from "./permissions.ts";
import type { Metadata } from "./store/types.ts";

export type Direct = Extract<Execute, { kind: "direct" }>;
export type Analysis = Extract<Execute, { kind: "analysis" }>;
export type Stage = "fetching" | "analyzing" | "cleaning up";
export interface Context {
  session: Metadata;
  deadline?: number;
  signal: AbortSignal;
  fresh(): Promise<void>;
  snapshot(index: number): Promise<{ rows: Row[]; more: boolean }>;
  progress(stage: Stage): void;
}
export interface DispatchServices {
  actions?: {
    create(context: Context, input: Direct): Promise<object>;
    status(context: Context, ticket: string): Promise<object>;
  };
  analysis?: (context: Context, input: Analysis) => Promise<object>;
}

function authorize(rt: Runtime, grant: Metadata, name: string) {
  const access = resolveSelection(rt.c, rt.scopes, grant.preset);
  const operation = operationFor(access?.tools ?? [], name);
  if (!grant.preset.startsWith("p2.") || !access || !operation) throw new HttpError(400);
  return { operation, origin: access.listener.origin };
}

function validate(rule: Operation, input: Direct) {
  const result = rule.args.safeParse(input.arguments);
  if (
    input.revision !== revision ||
    !result.success ||
    !record(result.data) ||
    (rule.approval && (!input.requestId || input.cursor !== undefined)) ||
    (!rule.approval && input.requestId !== undefined)
  )
    throw new HttpError(400);
  return result.data;
}

// Only the browser approval owner calls this after atomically claiming the
// immutable effect. Errors after sending are indeterminate. Never replay.
export async function dispatchApproved(
  rt: Runtime,
  grant: Metadata,
  access: string,
  input: Direct,
  signal: AbortSignal,
) {
  const current = await rt.grants.confirmGrant(grant);
  const { operation, origin } = authorize(rt, current, input.operation);
  if (!operation.approval) throw new HttpError(400);
  const args = validate(operation, input);
  const mail = input.operation === "send-mail";
  const body = mail
    ? {
        Message: {
          subject: args.subject,
          body: { contentType: "text", content: args.text },
          toRecipients: [{ emailAddress: { address: args.to } }],
        },
      }
    : args;
  signal.throwIfAborted();
  const result = await invoke(
    origin,
    access,
    input.operation,
    { body, confirm: true },
    signal,
    mail ? 202 : 201,
  );
  if (
    mail
      ? result.message !== "OK!" || Object.keys(result).length !== 1
      : typeof result.id !== "string" || !result.id
  )
    throw new HttpError(502);
}

function pageFrom(next: unknown, rule: Operation) {
  if (typeof next !== "string" || next.length > 4096) return;
  const u = URL.parse(next);
  if (u?.origin !== "https://graph.microsoft.com" || u.hash || u.username || u.password) return;
  const skip = u.searchParams.getAll("$skip");
  const token = u.searchParams.getAll("$skiptoken");
  if (
    !token.length &&
    skip.length === 1 &&
    /^\d{1,5}$/.test(skip[0]!) &&
    Number(skip[0]) <= 10000 &&
    rule.optional?.includes("skip")
  )
    return { skip: Number(skip[0]) };
  if (!skip.length && rule.projection && token.length === 1 && /^[A-Za-z0-9_+/=-]{1,1024}$/.test(token[0]!))
    return { skiptoken: token[0] };
}

function continuation(rt: Runtime, grant: Metadata, rule: Operation, input: Direct, args: Row) {
  const binding = digest(JSON.stringify([grant.pk, grant.preset, revision, rule.operation, args]));
  if (input.cursor !== undefined) {
    try {
      const page = decode<{ binding: string; args: Row }>(rt.c, "page", input.cursor);
      if (page.binding !== binding) throw Error();
      delete args.skip;
      Object.assign(args, page.args);
    } catch {
      throw new HttpError(400);
    }
  }
  return (data: Row) => {
    const projected = directResult(rule.operation, data);
    let next: Row | undefined = pageFrom(data["@odata.nextLink"], rule);
    let more = "@odata.nextLink" in data || !!data.truncated || !!data.incomplete;
    if (rule.operation === "search-files" && Array.isArray(projected.value)) {
      // The pinned driveItem search uses offset pagination inside hitsContainers.
      // Only generate continuations that still satisfy the reviewed argument limits.
      const additional = projected.value.some((row) =>
        row.hitsContainers.some((container: Row) => container.moreResultsAvailable === true),
      );
      if (additional) {
        more = true;
        const from = Number(args.from ?? 0) + Number(args.size ?? 10);
        if (rule.args.safeParse({ ...args, from }).success) next = { from };
      }
    }
    return {
      data: projected,
      more,
      ...(next && { nextCursor: encode(rt.c, "page", { binding, args: next }, 300) }),
    };
  };
}

function prepare(rt: Runtime, grant: Metadata, input: Analysis) {
  if (Buffer.byteLength(input.program) > 16384) throw new HttpError(400);
  const start = input.from + "T00:00:00Z";
  const end = new Date(Date.parse(start) + input.days * 86400000).toISOString();
  if (end.length !== 24) throw new HttpError(400);
  // Resolve the entire plan before any I/O. Never accept client aliases,
  // free-form filters or projections, including on later reads.
  return input.reads.map((read) => {
    const { operation, origin } = authorize(rt, grant, read.operation);
    if (!operation.projection || Object.keys(read.arguments).length) throw new HttpError(400);
    const mail = operation.projection === "mail";
    const args = mail
      ? {
          top: 100,
          select: "receivedDateTime,isRead",
          filter: "receivedDateTime ge " + start + " and receivedDateTime lt " + end,
        }
      : { top: 100, select: "start,isCancelled", startDateTime: start, endDateTime: end, timezone: "UTC" };
    return {
      origin,
      name: read.operation,
      args,
      project(data: Row) {
        if (!Array.isArray(data.value) || data.value.length > 100) throw new HttpError(502);
        const rows = data.value
          .map((row) => {
            if (!record(row)) throw new HttpError(502);
            const stamp = mail
              ? row.receivedDateTime
              : record(row.start) && row.start.timeZone === "UTC"
                ? row.start.dateTime
                : undefined;
            const flag = mail ? row.isRead : row.isCancelled;
            if (
              typeof stamp !== "string" ||
              !/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d+)?Z?$/.test(stamp) ||
              (mail && !stamp.endsWith("Z")) ||
              typeof flag !== "boolean"
            )
              throw new HttpError(502);
            const day = stamp.slice(0, 10);
            const time = Date.parse(stamp.endsWith("Z") ? stamp : stamp + "Z");
            if (!Number.isFinite(time) || new Date(time).toISOString().slice(0, 10) !== day)
              throw new HttpError(502);
            return mail ? { day, isRead: flag } : { day, isCancelled: flag };
          })
          .filter((row) => row.day >= input.from && row.day < end.slice(0, 10));
        return { rows, more: "@odata.nextLink" in data || !!data.truncated || !!data.incomplete };
      },
    };
  });
}

export async function dispatch(
  rt: Runtime,
  raw: string,
  grant: Metadata,
  input: Execute,
  signal: AbortSignal,
  progress: Context["progress"],
  deadline?: number,
) {
  async function current() {
    signal.throwIfAborted();
    const session = await within(signal, rt.grants.authoritative(raw));
    if (
      session.pk !== grant.pk ||
      session.preset !== grant.preset ||
      session.tid !== grant.tid ||
      session.oid !== grant.oid ||
      session.client_id !== grant.client_id
    )
      throw new HttpError(403);
    signal.throwIfAborted();
    return session;
  }
  const reads = input.kind === "analysis" ? prepare(rt, grant, input) : [];
  const consumed = new Set<number>();
  let stopped = false;
  let pending = 0;
  const {
    pk,
    id,
    tid,
    oid,
    client_id,
    preset,
    scopes,
    created_at,
    last_used_at,
    idle_expiry,
    absolute_expiry,
    status,
    type,
  } = grant;
  const context: Context = {
    session: {
      pk,
      id,
      tid,
      oid,
      client_id,
      preset,
      scopes,
      created_at,
      last_used_at,
      idle_expiry,
      absolute_expiry,
      status,
      type,
    },
    signal,
    deadline,
    progress(stage) {
      if (!signal.aborted) progress(stage);
    },
    async fresh() {
      await current();
    },
    async snapshot(index) {
      const read = reads[index];
      if (!read || consumed.has(index) || stopped || pending >= 2) throw new HttpError(400);
      if (!rt.sessions.take(pk, 60, 6000)) throw new HttpError(429);
      consumed.add(index);
      pending++;
      try {
        const { access } = await current();
        if (stopped) throw new HttpError(429);
        const data = await invoke(read.origin, access, read.name, read.args, signal);
        await current();
        return read.project(data);
      } catch (e) {
        stopped = true;
        throw e;
      } finally {
        pending--;
      }
    },
  };
  const { actions, analysis } = rt.services;
  let output: object;
  if (input.kind === "analysis") {
    if (!analysis) throw new HttpError(503);
    output = await analysis(context, input);
  } else if (input.kind === "status") {
    if (!actions) throw new HttpError(503);
    output = await actions.status(context, input.ticket);
  } else {
    const { operation, origin } = authorize(rt, grant, input.operation);
    const args = validate(operation, input);
    if (operation.approval) {
      if (!actions) throw new HttpError(503);
      output = await actions.create(context, { ...input, arguments: args });
    } else {
      const finish = continuation(rt, grant, operation, input, args);
      const select = directSelect(operation.operation);
      if (select) args.select = select;
      if (operation.optional?.includes("top") && args.top === undefined) args.top = 10;
      if (operation.operation === "list-mail-messages" && typeof args.search === "string") {
        if (args.skip !== undefined) throw new HttpError(400);
        args.search = JSON.stringify(args.search);
      }
      const { access } = await current();
      output = finish(await invoke(origin, access, input.operation, args, signal));
    }
  }
  await current();
  return output;
}
