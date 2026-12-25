# Start with the example

The example is a complete MCP server on the proxy, with its own small API behind it. Run it on your machine first. It needs no tenant and no Cloudflare account, and all data is synthetic.

| Directory | Role |
| --- | --- |
| [gateway](https://github.com/novotnyllc/m365mcp/tree/main/examples/entra-mcp/gateway) | The MCP server. It uses the proxy for sign-in, consent and token storage, and offers two tools |
| [backend](https://github.com/novotnyllc/m365mcp/tree/main/examples/entra-mcp/backend) | A protected API. It validates the person's token and the gateway's identity for each call |

```mermaid
flowchart LR
    accTitle: The gateway and backend of the example
    Client["MCP client"] -->|"proxy token"| Gateway["Gateway Worker with the proxy"]
    Gateway <-->|"sign-in and token exchange"| Entra["Microsoft Entra ID"]
    Gateway -->|"private binding with the person's delegated token"| Backend["Backend Worker"]
```

## Build and test

Use Node 26 from the repository root.

```sh
npm ci --ignore-scripts
npm run test:example
npm run build:example
```

The tests run both Workers in the local Workers runtime against a synthetic Entra. One of them signs people in, calls both tools, renews a token and revokes a connection. The test file [binding.test.mjs](https://github.com/novotnyllc/m365mcp/blob/main/examples/entra-mcp/gateway/test/binding.test.mjs) is the best place to see the whole flow in one place.

The build writes two bundles under `dist/examples/entra-mcp` and contacts no account.

## Run it

Give the gateway a storage key and a policy with nobody invited. Wrangler reads them from `.dev.vars`, which Git ignores.

```sh
node -e '
const key = crypto.randomBytes(32).toString("base64url");
console.log("BROKER_KEYS=" + JSON.stringify({active: "local", keys: {local: key}}));
console.log("BROKER_POLICY=" + JSON.stringify({version: "v1", tenants: {}}));
' > examples/entra-mcp/gateway/.dev.vars
```

Start both Workers. The proxy answers only requests for its own HTTPS origin, so Wrangler has to serve HTTPS and present the host name from the configuration. The two `--var` values stand in for a Worker identity.

```sh
npx wrangler dev \
  -c examples/entra-mcp/gateway/wrangler.jsonc -c examples/entra-mcp/backend/wrangler.jsonc \
  --port 8799 --local-protocol https --host entra-mcp-example.example.invalid \
  --var ENTRA_OIDC_ISSUER:https://oidc.cloudflare.com/accounts/00000000000000000000000000000000 \
  --var ENTRA_OIDC_SUBJECT:worker:local
```

Wrangler warns that OIDC token bindings do not support local development. That is expected. In another terminal, look at what an MCP client would see. The `-k` flag accepts Wrangler's local certificate.

```sh
curl -k https://127.0.0.1:8799/.well-known/oauth-authorization-server
curl -k -i https://127.0.0.1:8799/mcp
curl -k https://127.0.0.1:8799/register -H 'Content-Type: application/json' \
  -d '{"client_name": "Local test", "redirect_uris": ["http://127.0.0.1/callback"]}'
```

| Request | Answer |
| --- | --- |
| Metadata | The endpoints and what the proxy supports |
| `/mcp` without a token | 401 with the address of the resource metadata |
| `/register` | 201 with a client identifier. The registration is encrypted inside the identifier |

Start a sign-in as the built-in Connection check client.

```sh
curl -k -i -G https://127.0.0.1:8799/authorize \
  -d response_type=code -d code_challenge_method=S256 \
  -d code_challenge=AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA \
  --data-urlencode redirect_uri=http://127.0.0.1:3000/callback \
  --data-urlencode client_id=https://entra-mcp-example.example.invalid/clients/connection-check.json
```

The answer is a redirect to Microsoft with a cookie for this sign-in. It asks only for `openid` and `profile`, because the first trip only identifies the person.

This is as far as a local run goes. The application ID is a placeholder, so Microsoft would refuse it, and only a deployed Worker can get the identity that Entra trusts. The tests cover the rest with synthetic parties.

## What to read in the code

- [gateway/src/index.ts](https://github.com/novotnyllc/m365mcp/blob/main/examples/entra-mcp/gateway/src/index.ts) creates the proxy with its options.
- [gateway/src/backend.ts](https://github.com/novotnyllc/m365mcp/blob/main/examples/entra-mcp/gateway/src/backend.ts) is the request handler. It accepts two fixed calls, checks the connection again and sends one request.
- [backend/index.ts](https://github.com/novotnyllc/m365mcp/blob/main/examples/entra-mcp/backend/index.ts) validates the person's token.
- [backend/gateway-identity.ts](https://github.com/novotnyllc/m365mcp/blob/main/examples/entra-mcp/backend/gateway-identity.ts) checks that the call came from the deployed gateway.

Next, [put the proxy in front of your own API](your-api.md).
