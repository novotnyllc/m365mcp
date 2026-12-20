import type { Grant, Right } from "@m365mcp/broker/src/oauth.ts";
import type { Signals } from "@m365mcp/broker/src/signals.ts";
import { boundedText, parseUniqueJSON } from "@m365mcp/broker/src/body.ts";

export type BackendBindings = {
  BACKEND: { fetch(request: Request): Promise<Response> };
  BACKEND_OIDC: Pick<OidcTokenBinding, "getToken">;
};
type Access = Pick<Grant, "rights" | "dispatch" | "recheck">;
type Fields = Record<string, unknown>;

export const serverInfo = { name: "scope-ferry", title: "Sample Workspace", version: "1.0.0" } as const;
const protocolVersion = "2025-11-25";
const legacy = "2025-06-18";
const contract = "fixture-v2";
const method = "tools/call";
const uuid = /^(?:[a-f0-9]{8}-[a-f0-9]{4}-[1-8][a-f0-9]{3}-[89ab][a-f0-9]{3}-[a-f0-9]{12}|0{8}-0{4}-0{4}-0{4}-0{12}|f{8}-f{4}-f{4}-f{4}-f{12})$/i;

// Only reviewed, literal inputs and outputs cross this private binding. Change the contract at both ends together.
export const rights = [
  {
    id: "fixture.read", revision: contract, effect: "read", scopes: ["Fixture.Read"],
    label: "Read the sample", description: "Read a single example that always returns “sample”.",
    limits: { method, name: "fixture_read", arguments: { target: "sample" }, text: "sample" },
  },
  {
    id: "fixture.write", revision: contract, effect: "write", scopes: ["Fixture.Write"],
    label: "Simulate a write", description: "Send the test value “probe” to the sample. No data is changed.",
    limits: { method, name: "fixture_write", arguments: { target: "sample", value: "probe" }, text: "simulated" },
  },
] as const satisfies readonly Right[];
type Route = typeof rights[number];

function object(value: unknown): value is Fields {
  return !!value && typeof value === "object" && !Array.isArray(value);
}

function only(record: Fields, ...keys: string[]) {
  return Object.keys(record).every(key => keys.includes(key));
}

function matches(args: unknown, expected: Fields) {
  return object(args) && Object.keys(args).length === Object.keys(expected).length
    && Object.entries(expected).every(([key, value]) => args[key] === value);
}

function describe({ limits, effect, description }: Route) {
  return {
    name: limits.name,
    description,
    inputSchema: {
      type: "object",
      properties: Object.fromEntries(Object.entries(limits.arguments).map(([key, value]) =>
        [key, { type: "string", const: value }])),
      required: Object.keys(limits.arguments),
      additionalProperties: false,
    },
    annotations: { readOnlyHint: effect === "read", destructiveHint: false, idempotentHint: true, openWorldHint: false },
  };
}

async function forward({ BACKEND, BACKEND_OIDC }: BackendBindings, access: Access, route: Route) {
  let identity: string;
  try {
    identity = await BACKEND_OIDC.getToken();
    if (identity.length > 16384 || !/^[\w-]+\.[\w-]+\.[\w-]+$/.test(identity)) return null;
  } catch {
    return null;
  }
  access.recheck();
  const { method, name, arguments: args, text } = route.limits;
  const envelope = { jsonrpc: "2.0", id: 1 };
  const result = { content: [{ type: "text", text }] };
  const expected = JSON.stringify({ ...envelope, result });
  const accepted = await access.dispatch(route.id, bearer => {
    const request = new Request("https://backend.invalid/mcp", {
      method: "POST", redirect: "manual", signal: AbortSignal.timeout(10_000),
      headers: {
        Authorization: "Bearer " + bearer, "Content-Type": "application/json",
        Accept: "application/json, text/event-stream", "MCP-Protocol-Version": protocolVersion,
        "X-Scope-Ferry-Contract": route.revision, "X-Scope-Ferry-Identity": identity,
      },
      body: JSON.stringify({ ...envelope, method, params: { name, arguments: args } }),
    });
    return async () => {
      try {
        const response = await BACKEND.fetch(request);
        if (response.status !== 200 || response.redirected || response.headers.get("Content-Type") !== "application/json") {
          void response.body?.cancel().catch(() => {});
          return false;
        }
        return await boundedText(response, expected.length) === expected;
      } catch {
        return false;
      }
    };
  });
  return accepted ? result : null;
}

function failure(id: unknown, code: number, message: string, status = 200) {
  return Response.json({ jsonrpc: "2.0", id, error: { code, message } }, { status });
}

function validId(id: unknown) {
  return Number.isSafeInteger(id) || (typeof id === "string" && id.length <= 128);
}

export async function handle(request: Request, access: Access, backend: BackendBindings,
  signals: Pick<Signals, "count">): Promise<Response> {
  if (request.method !== "POST") return new Response(null, { status: 405, headers: { Allow: "POST" } });
  if (!/^application\/json(?:\s*;\s*charset=utf-8)?$/i.test(request.headers.get("Content-Type") ?? "")) {
    return new Response(null, { status: 415 });
  }
  const version = request.headers.get("MCP-Protocol-Version");
  if (version !== null && version !== protocolVersion && version !== legacy) return new Response(null, { status: 400 });
  let rpc: unknown;
  try {
    rpc = parseUniqueJSON(await boundedText(request, 16 * 1024));
  } catch {
    return failure(null, -32700, "Parse error", 400);
  }
  access.recheck();
  if (!object(rpc) || !only(rpc, "id", "jsonrpc", "method", "params") || rpc.jsonrpc !== "2.0"
    || typeof rpc.method !== "string" || (rpc.method === "notifications/initialized" ? "id" in rpc : !validId(rpc.id))) {
    return failure(null, -32600, "Invalid request", 400);
  }
  const id = rpc.id;
  const done = (result: unknown) => Response.json({ jsonrpc: "2.0", id, result });
  const invalid = () => failure(id ?? null, -32602, "Invalid params");
  const params = rpc.params === undefined ? {} : rpc.params;
  if (!object(params)) return invalid();
  const selector = request.headers.get("MCP-Name");
  if ((request.headers.has("MCP-Method") && request.headers.get("MCP-Method") !== rpc.method)
    || (selector !== null && (rpc.method !== method || selector !== params.name))) return invalid();
  const { _meta = {}, ...fields } = params;
  if (!object(_meta) || !only(_meta, "openai/readOnly", "progressToken", "threadId")
    || ("threadId" in _meta && (rpc.method !== method || typeof _meta.threadId !== "string" || !uuid.test(_meta.threadId)))
    || ("openai/readOnly" in _meta && typeof _meta["openai/readOnly"] !== "boolean")
    || ("progressToken" in _meta && (_meta.progressToken === "" || !validId(_meta.progressToken)))) return invalid();

  if (rpc.method === "initialize") {
    const { protocolVersion: requested, capabilities, clientInfo } = fields;
    if (!only(fields, "protocolVersion", "capabilities", "clientInfo")
      || typeof requested !== "string" || !/^\d{4}-\d{2}-\d{2}$/.test(requested)
      || (version !== null && requested !== version) || !object(capabilities) || !object(clientInfo)
      || typeof clientInfo.name !== "string" || typeof clientInfo.version !== "string") return invalid();
    return done({
      protocolVersion: requested === legacy ? legacy : protocolVersion,
      capabilities: { tools: {} },
      serverInfo,
    });
  }
  if (rpc.method === "notifications/initialized") return new Response(null, { status: only(fields) ? 202 : 400 });
  if (rpc.method === "ping") return only(fields) ? done({}) : invalid();

  // The broker intersects each frozen right with live policy and proven delegated scopes before dispatch.
  const allowed = rights.filter(route => (_meta["openai/readOnly"] !== true || route.effect === "read")
    && access.rights.some(right => right.id === route.id && right.revision === route.revision
      && right.mode === undefined && right.effect === route.effect
      && right.scopes.length === 1 && right.scopes[0] === route.scopes[0]
      && JSON.stringify(right.limits) === JSON.stringify(route.limits)));
  if (rpc.method === "tools/list") return only(fields) ? done({ tools: allowed.map(describe) }) : invalid();
  if (rpc.method !== method) return failure(id, -32601, "Method not found");
  const route = allowed.find(({ limits }) => limits.name === fields.name);
  if (!route || !only(fields, "name", "arguments") || !matches(fields.arguments, route.limits.arguments)) {
    signals.count("backend_denied");
    return invalid();
  }

  const result = await forward(backend, access, route);
  if (!result) signals.count("backend_failure");
  access.recheck();
  return result ? done(result) : failure(id, -32603, "Backend unavailable");
}
