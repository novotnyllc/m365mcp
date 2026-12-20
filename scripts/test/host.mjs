import { isDeepStrictEqual } from "node:util";

const client = "https://chatgpt.com/oauth/codex/client.json";
const grants = ["authorization_code", "refresh_token"];

async function check(url, expected, read) {
  const response = await read(url, {
    redirect: "error", credentials: "omit", signal: AbortSignal.timeout(10000),
  });
  if (response.status !== 200 || !/^application\/json(?:;|$)/i.test(response.headers.get("content-type"))) {
    throw new Error("Expected public JSON");
  }
  const document = await response.json();
  for (const [field, value] of Object.entries(expected)) {
    if (!isDeepStrictEqual(document?.[field], value)) throw new Error("Metadata mismatch");
  }
  if (Object.hasOwn(document, "registration_endpoint")) throw new Error("Unexpected DCR");
}

export async function checkHost(issuer, read = fetch) {
  if (!issuer.startsWith("https://") || new URL(issuer).origin !== issuer) {
    throw new Error("Expected canonical HTTPS origin");
  }
  await check(client, {
    client_id: client, client_name: "Codex", application_type: "native",
    redirect_uris: ["http://127.0.0.1/callback", "http://localhost/callback"],
    token_endpoint_auth_method: "none", token_endpoint_auth_methods_supported: ["none"],
    grant_types: grants, response_types: ["code"],
  }, read);
  await check(issuer + "/.well-known/oauth-protected-resource/mcp", {
    resource: issuer + "/mcp", authorization_servers: [issuer],
    scopes_supported: ["mcp"], bearer_methods_supported: ["header"],
  }, read);
  await check(issuer + "/.well-known/oauth-authorization-server", {
    issuer, authorization_endpoint: issuer + "/authorize", token_endpoint: issuer + "/token",
    revocation_endpoint: issuer + "/revoke", revocation_endpoint_auth_methods_supported: ["none"],
    client_id_metadata_document_supported: true, authorization_response_iss_parameter_supported: true,
    response_types_supported: ["code"], grant_types_supported: grants,
    code_challenge_methods_supported: ["S256"], token_endpoint_auth_methods_supported: ["none"],
    scopes_supported: ["mcp"],
  }, read);
}

if (import.meta.main) {
  try {
    await checkHost(process.argv[2] ?? "");
    console.log("Public OAuth metadata matches the Codex profile. Sign-in untested.");
  } catch {
    console.error("Host preflight failed. Check the HTTPS origin and review public metadata.");
    process.exitCode = 1;
  }
}
