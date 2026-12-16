import dns from "node:dns/promises";
import https from "node:https";
import type { IncomingMessage } from "node:http";
import net from "node:net";
import { parseArgs } from "node:util";
import { randomBytes } from "node:crypto";

class Failure extends Error {}

interface Reply {
  status: number;
  body: string;
  headers: IncomingMessage["headersDistinct"];
}

function single(values: string[] | undefined, expected: string) {
  return values?.length === 1 && values[0] === expected;
}
function plainDenial({ headers }: Reply) {
  return ["location", "refresh", "set-cookie", "content-disposition"].every((name) => !headers[name]);
}
function mcpChallenge(reply: Reply, origin: string) {
  return (
    reply.status === 401 &&
    plainDenial(reply) &&
    single(
      reply.headers["www-authenticate"],
      `Bearer resource_metadata="${origin}/.well-known/oauth-protected-resource"`,
    ) &&
    single(reply.headers["content-type"], "application/json") &&
    single(reply.headers["cache-control"], "no-store") &&
    single(reply.headers["x-content-type-options"], "nosniff") &&
    reply.body === '{"error":"invalid_token"}'
  );
}

function requireCheck(ok: unknown, message: string): asserts ok {
  if (!ok) throw new Failure(message);
}
function request(hostname: string, path: string, method = "GET") {
  // Keep the request target literal. URL resolution would collapse the traversal probe.
  return new Promise<Reply>((resolve, reject) => {
    const req = https.request(
      { hostname, path, method, rejectUnauthorized: true, agent: false, signal: AbortSignal.timeout(90000) },
      (response) => {
        response.setEncoding("utf8");
        let body = "";
        response.on("data", (chunk) => {
          body += chunk;
          if (body.length > 65536) response.destroy(new Failure("Oversized HTTP response"));
        });
        response.on("error", reject);
        response.on("end", () =>
          resolve({ status: response.statusCode!, headers: response.headersDistinct, body }),
        );
      },
    );
    req.on("error", reject);
    req.end();
  });
}
function checkIsolation(host: string, port: number) {
  return new Promise<void>((resolve, reject) => {
    const socket = net.connect({ host, port, timeout: 5000 });
    socket.once("connect", () => {
      socket.destroy();
      reject(new Failure("Unexpected public listener on port " + port));
    });
    socket.once("timeout", () => {
      socket.destroy();
      resolve();
    });
    socket.once("error", (error: NodeJS.ErrnoException) => {
      if (error.code === "ECONNREFUSED" || error.code === "ETIMEDOUT") resolve();
      else reject(new Failure("Inconclusive TCP probe on port " + port));
    });
  });
}

export async function smoke(args: string[]) {
  const { values, tokens } = parseArgs({
    args,
    tokens: true,
    options: { url: { type: "string" }, "aca-fqdn": { type: "string" } },
  });
  const base = URL.parse(values.url ?? "");
  requireCheck(
    tokens.length === Object.keys(values).length &&
      base?.protocol === "https:" &&
      !base.port &&
      (values.url === base.origin || values.url === base.origin + "/"),
    "Supply --url as a canonical HTTPS origin",
  );
  const fqdn = values["aca-fqdn"] ?? base.hostname;
  requireCheck(
    /^(?:[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.){2,}azurecontainerapps\.io$/.test(fqdn),
    "Supply --aca-fqdn with the Container App default hostname",
  );
  for (const route of ["/healthz", "/readyz"]) {
    const check = await request(base.hostname, route);
    requireCheck(check.status === 200 && !check.body, route + " must return an empty 200");
  }
  const resource = await request(base.hostname, "/.well-known/oauth-protected-resource");
  const protectedMetadata = JSON.parse(resource.body);
  requireCheck(
    resource.status === 200 &&
      protectedMetadata?.resource === base.origin + "/mcp" &&
      Array.isArray(protectedMetadata.authorization_servers) &&
      protectedMetadata.authorization_servers.length === 1 &&
      protectedMetadata.authorization_servers[0] === base.origin,
    "Protected-resource metadata mismatch",
  );
  const server = await request(base.hostname, "/.well-known/oauth-authorization-server");
  const metadata = JSON.parse(server.body);
  requireCheck(
    server.status === 200 &&
      metadata?.issuer === base.origin &&
      metadata.authorization_endpoint === base.origin + "/authorize" &&
      metadata.token_endpoint === base.origin + "/token" &&
      metadata.revocation_endpoint === base.origin + "/revoke",
    "Authorization-server metadata mismatch",
  );
  const challenge = await request(base.hostname, "/mcp", "POST");
  requireCheck(mcpChallenge(challenge, base.origin), "Unexpected MCP challenge");
  const stream = await request(base.hostname, "/mcp");
  requireCheck(
    stream.status === 405 && plainDenial(stream) && !stream.body &&
      single(stream.headers.allow, "POST") && single(stream.headers["cache-control"], "no-store"),
    "Unexpected MCP stream response",
  );
  requireCheck((await request(base.hostname, "/smoke-unknown")).status === 404, "Unknown route was accepted");
  const traversal = await request(base.hostname, "/attachment/../mcp", "POST");
  // An intermediary may collapse the literal target to /mcp before the sidecar sees it.
  requireCheck(
    ([400, 404].includes(traversal.status) && plainDenial(traversal)) || mcpChallenge(traversal, base.origin),
    "Unexpected attachment traversal response",
  );
  const ticket = randomBytes(32).toString("base64url");
  const download = await request(base.hostname, "/attachment?t=" + ticket);
  requireCheck(
    download.status === 404 &&
      single(download.headers["content-disposition"], "attachment") &&
      single(download.headers["x-content-type-options"], "nosniff") &&
      single(download.headers["content-security-policy"], "sandbox; default-src 'none'"),
    "Missing attachment isolation",
  );
  // Malformed and intentionally unrelated to any user's approval ticket.
  const invalid = await request(base.hostname, "/actions/" + randomBytes(90).toString("base64url"));
  requireCheck(
    invalid.status === 403 && plainDenial(invalid) &&
      single(invalid.headers["cache-control"], "no-store") && invalid.body.includes("Review unavailable"),
    "Invalid approval URL did not fail closed",
  );
  const records = await dns.lookup(fqdn, { all: true });
  requireCheck(records.length, "No Container App address");
  await Promise.all(records.flatMap(({ address }) => [3000, 3001].map((port) => checkIsolation(address, port))));
}
if (import.meta.main) {
  try {
    await smoke(process.argv.slice(2));
    console.log(
      "TLS, probes, metadata, anonymous denials and invalid-ticket headers passed. No connection to ACA ports 3000 or 3001.",
    );
  } catch (error) {
    console.error(
      error instanceof Failure ? error.message : "Smoke failed. Check arguments, DNS, TLS and server responses.",
    );
    process.exitCode = 1;
  }
}
