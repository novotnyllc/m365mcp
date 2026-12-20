import assert from "node:assert/strict";
import { test } from "node:test";
import { checkHost } from "./host.mjs";

test("preflight checks only public discovery and rejects pin or issuer drift", async () => {
  const issuer = "https://test.example";
  const client = "https://chatgpt.com/oauth/codex/client.json";
  const cimd = {
    client_id: client, client_name: "Codex", application_type: "native",
    redirect_uris: ["http://127.0.0.1/callback", "http://localhost/callback"],
    token_endpoint_auth_method: "none", token_endpoint_auth_methods_supported: ["none"],
    grant_types: ["authorization_code", "refresh_token"], response_types: ["code"],
  };
  const resource = {
    resource: issuer + "/mcp", authorization_servers: [issuer],
    scopes_supported: ["mcp"], bearer_methods_supported: ["header"],
  };
  const server = {
    issuer, authorization_endpoint: issuer + "/authorize", token_endpoint: issuer + "/token",
    revocation_endpoint: issuer + "/revoke", revocation_endpoint_auth_methods_supported: ["none"],
    client_id_metadata_document_supported: true, authorization_response_iss_parameter_supported: true,
    response_types_supported: ["code"], grant_types_supported: ["authorization_code", "refresh_token"],
    code_challenge_methods_supported: ["S256"], token_endpoint_auth_methods_supported: ["none"],
    scopes_supported: ["mcp"],
  };
  const documents = new Map([
    [client, cimd],
    [issuer + "/.well-known/oauth-protected-resource/mcp", resource],
    [issuer + "/.well-known/oauth-authorization-server", server],
  ]);
  const read = (url, options) => {
    assert.equal(options.redirect, "error");
    assert.equal(options.credentials, "omit");
    return Response.json(documents.get(url));
  };
  await checkHost(issuer, read);
  await assert.rejects(checkHost(issuer + "/mcp", read), /origin/);
  server.registration_endpoint = issuer + "/register";
  await assert.rejects(checkHost(issuer, read), /DCR/);
  delete server.registration_endpoint;
  server.authorization_response_iss_parameter_supported = false;
  await assert.rejects(checkHost(issuer, read), /mismatch/);
  server.authorization_response_iss_parameter_supported = true;
  resource.resource += "/";
  await assert.rejects(checkHost(issuer, read), /mismatch/);
  resource.resource = issuer + "/mcp";
  cimd.redirect_uris.push("https://other.example");
  await assert.rejects(checkHost(issuer, read), /mismatch/);
});
