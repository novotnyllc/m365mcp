# Install with an agent

This page is both a prompt you can hand to a coding agent and a runbook for the agent itself. It sets up Connector for M365 from a tagged release while keeping destructive, identity, and secret-handling steps under human approval.

For the full human walkthrough, start at [Set up Microsoft 365](index.md). For a compact machine-readable index of the whole site, fetch [`llms.txt`](https://novotnyllc.github.io/m365mcp/llms.txt).

## Prompt for a coding agent

Copy this into Claude Code, Codex, Gemini CLI, OpenCode, or another coding agent working in a private local terminal:

```text
Follow https://novotnyllc.github.io/m365mcp/m365/agent-install/ to set up Connector for M365 from the latest tagged release of novotnyllc/m365mcp.
Verify the local checkout and tests first, ask me for my Azure subscription, tenant ID, operator object ID, Cloudflare domain, and Worker name before creating any configuration, and stop for my explicit approval before every Entra --apply, Cloudflare deploy, secret upload, or admin consent step.
Never commit anything under apps/m365/private/ or print secrets into files tracked by Git.
```

## Runbook for agents

### Boundaries

Follow these rules without exception:

- **Run without extra approval:** clone or check out a release tag, run `npm ci --ignore-scripts`, run local checks/tests/dry-run builds, read non-secret account metadata (`az account show`, `az ad signed-in-user show`), run `scripts/setup-entra.ts` in plan-only mode (no `--apply`) or read-only verification mode (`--verify-registration`, `--verify-consent`), and verify public HTTPS endpoints.
- **Stop and get explicit human approval before:**
  - Running `scripts/setup-entra.ts --apply <digest>` (show the operator the printed plan and digest first).
  - Running `wrangler deploy` or `wrangler secret put` against the operator's Cloudflare account.
  - Opening or sharing a tenant admin consent URL.
  - Inviting users or widening `scopes` in `BROKER_POLICY`.
- **Never:**
  - Commit `apps/m365/private/`, keys, policy files, or real tenant/user/app IDs to Git.
  - Run `npm install` or `npm ci` without `--ignore-scripts`.
  - Pass `--apply` with an unreviewed digest, or invent GUIDs, domains, or account IDs.
  - Enable `workers_dev`, `preview_urls`, or Workers observability logs in the Worker config.

### Prerequisites to check first

Verify local tooling before asking the operator for inputs:

```sh
node -v        # Requires Node 26.x
az version     # Required for Entra app registration and consent verification
git --version
```

Stop and tell the operator what is missing if Node 26.x or Azure CLI is unavailable.

### Step 1. Check out a tagged release and verify locally

```sh
git clone https://github.com/novotnyllc/m365mcp.git
cd m365mcp
git fetch --tags
# Replace v1.0.0 with the target release tag if newer:
git checkout v1.0.0
npm ci --ignore-scripts
npm run check
npm run lint
npm test
npm run build
```

All four commands must pass before touching Entra or Cloudflare. The build is a local Wrangler dry run and contacts no account.

### Step 2. Collect operator inputs

Ask the operator for these values and confirm the signed-in Azure account:

- `SUBSCRIPTION`: Azure subscription ID in the home Entra tenant (no Azure resources are created).
- `ORIGIN`: HTTPS origin for the connector, without a trailing slash or path (for example `https://connector.example.com`).
- `WORKER_NAME`: Cloudflare Worker name (for example `m365mcp`).
- `LEVELS_TO_OFFER`: Start with `read-only` unless the tenant administrator has explicitly approved `standard` or `elevated` (writes execute immediately with no connector confirmation prompt).

Confirm the Azure session and capture `TENANT` and `OPERATOR_OID` (lowercase GUIDs):

```sh
az account set --subscription "$SUBSCRIPTION"
az account show --query '{account:user.name,subscription:id,tenant:tenantId}'
az ad signed-in-user show --query id --output tsv
```

Confirm with the operator that the printed account and tenant match the intended directory.

### Step 3. Register the three Entra applications

Run the helper in plan mode first for each level (`read-only`, `standard`, `elevated`), show the full plan output to the operator, and run `--apply "<digest>"` only after approval. See [Register the Entra applications](setup.md) for details.

```sh
node scripts/setup-entra.ts \
  --subscription "$SUBSCRIPTION" --tenant "$TENANT" --operator "$OPERATOR_OID" \
  --level read-only --name "Connector for M365 (Read-only)" --origin "$ORIGIN"
```

Repeat for:

- `--level standard --name "Connector for M365 (Standard)"`
- `--level elevated --name "Connector for M365 (Elevated)"`

Record the three returned client IDs:

| Level | Worker variable |
| --- | --- |
| `read-only` | `ENTRA_READ_CLIENT_ID` |
| `standard` | `ENTRA_STANDARD_CLIENT_ID` |
| `elevated` | `ENTRA_CLIENT_ID` |

### Step 4. Prepare private Worker configuration and secrets

Create the Git-ignored private directory and configuration copy (never commit `apps/m365/private/`):

```sh
APP=apps/m365
mkdir -p "$APP/private"
sed 's#"src/index.ts"#"../src/index.ts"#' "$APP/wrangler.jsonc" > "$APP/private/wrangler.jsonc"
```

In `apps/m365/private/wrangler.jsonc`:

1. Set `"name"` to `$WORKER_NAME`.
2. Add `"vars"` with `ISSUER`, `ENTRA_CLIENT_ID`, `ENTRA_READ_CLIENT_ID`, and `ENTRA_STANDARD_CLIENT_ID`.
3. Keep `compatibility_flags` (including `global_fetch_strictly_public`), `workers_dev: false`, `preview_urls: false`, and `observability.enabled: false`.
4. Leave `"routes": []` and omit `ENTRA_OIDC_ISSUER` / `ENTRA_OIDC_SUBJECT` until after the first closed deploy.

Generate an initial storage key and a closed policy (nobody invited) with restrictive file permissions:

```sh
(umask 077
node -p 'JSON.stringify({active: "k1", keys: {k1: crypto.randomBytes(32).toString("base64url")}})' > "$APP/private/keys.json"
echo '{"version": "v1", "tenants": {}}' > "$APP/private/policy.json")
```

**Checkpoint:** Have the operator save `apps/m365/private/keys.json` in their secret manager and approve deploying the closed Worker and uploading `BROKER_KEYS` and `BROKER_POLICY`.

```sh
npx wrangler deploy --config "$APP/private/wrangler.jsonc" &&
npx wrangler secret put BROKER_KEYS --config "$APP/private/wrangler.jsonc" < "$APP/private/keys.json" &&
npx wrangler secret put BROKER_POLICY --config "$APP/private/wrangler.jsonc" < "$APP/private/policy.json" &&
rm -f "$APP/private/keys.json"
```

Capture the printed `ENTRA_OIDC_ISSUER` (`https://oidc.cloudflare.com/accounts/<account-id>`) and `ENTRA_OIDC_SUBJECT` (`worker:<worker-id>`), add both to `"vars"` in `apps/m365/private/wrangler.jsonc`, and redeploy after operator approval.

### Step 5. Attach Worker identity and verify Entra consent

Export the Worker identity values printed in Step 4:

```sh
CF_ISSUER="https://oidc.cloudflare.com/accounts/<account-id>"
CF_SUBJECT="worker:<worker-id>"
```

For each of the three applications, preview and (after approval) apply the federated credential binding to `CF_ISSUER` and `CF_SUBJECT`, then verify:

```sh
node scripts/setup-entra.ts \
  --subscription "$SUBSCRIPTION" --tenant "$TENANT" --operator "$OPERATOR_OID" \
  --level "$LEVEL" --name "$NAME" --origin "$ORIGIN" \
  --client-id "$CLIENT_ID" --issuer "$CF_ISSUER" --subject "$CF_SUBJECT"
# After operator reviews the plan, re-run with --apply "<digest>", then verify:
node scripts/setup-entra.ts \
  --subscription "$SUBSCRIPTION" --tenant "$TENANT" --operator "$OPERATOR_OID" \
  --level "$LEVEL" --name "$NAME" --origin "$ORIGIN" \
  --client-id "$CLIENT_ID" --issuer "$CF_ISSUER" --subject "$CF_SUBJECT" \
  --verify-registration
```

For each level the tenant will offer, prepare the admin consent check (interactive terminal only). If it prints a consent URL, hand it to the tenant administrator to approve in a browser. If it reports `already-approved` without printing a URL (for example on a resumed setup), proceed directly to `--verify-consent`. If it stops with `Incomplete tenant consent`, follow [If consent is incomplete](open.md#if-consent-is-incomplete).

```sh
node scripts/setup-entra.ts \
  --subscription "$SUBSCRIPTION" --tenant "$TENANT" --operator "$OPERATOR_OID" \
  --level "$LEVEL" --name "$NAME" --origin "$ORIGIN" \
  --client-id "$CLIENT_ID" --issuer "$CF_ISSUER" --subject "$CF_SUBJECT" \
  --prepare-admin-consent

# After administrator approves in browser (or if already-approved):
node scripts/setup-entra.ts \
  --subscription "$SUBSCRIPTION" --tenant "$TENANT" --operator "$OPERATOR_OID" \
  --level "$LEVEL" --client-id "$CLIENT_ID" --origin "$ORIGIN" \
  --verify-consent --consent tenant
```

### Step 6. Bind the custom domain and invite the first test member

1. Add `"routes": [{ "pattern": "<hostname>", "custom_domain": true }]` to `apps/m365/private/wrangler.jsonc` and deploy after operator approval.
2. Verify all three public endpoints before inviting anyone (stop immediately if any check fails):

```sh
curl -fsS "$ORIGIN/.well-known/oauth-authorization-server" \
  | node -e 'const d = JSON.parse(require("fs").readFileSync(0,"utf8")); if (d.issuer !== process.argv[1]) process.exit(1); console.log("issuer ok:", d.issuer)' "$ORIGIN" &&
curl -fsS "$ORIGIN/clients/connection-check.json" > /dev/null && echo "connection-check ok" &&
test "$(curl -s -o /dev/null -w '%{http_code}' "$ORIGIN/mcp")" = "401" && echo "unauthenticated 401 ok"
```

3. Print the exact scope list for the highest level the operator approved (`read-only`, `standard`, or `elevated`; default to `read-only`):

```sh
APPROVED_LEVEL="read-only" # or "standard" / "elevated" if explicitly approved
node -e 'import("./packages/graph/src/scopes.ts").then(m => { const s = m.levelScopes[process.argv[1]]; if (!s) process.exit(1); console.log(JSON.stringify(s)); })' "$APPROVED_LEVEL"
```

4. Update `apps/m365/private/policy.json` with the tenant ID, optional `label`, the single test member's lowercase object ID under `invited`, and the printed `scopes`. Upload after operator approval, then follow [Confirm that a change is active](../proxy/operate.md#confirm-that-a-change-is-active) to verify both 100% traffic and that the Durable Object has loaded the new policy version before starting the sign-in test:

```sh
npx wrangler secret put BROKER_POLICY --config "$APP/private/wrangler.jsonc" < "$APP/private/policy.json" &&
npx wrangler deployments status --config "$APP/private/wrangler.jsonc"
```

### Step 7. Connect an MCP client

Once the deployment is verified, connect a client to `$ORIGIN/mcp`:

```sh
# Claude Code
claude mcp add --transport http m365 "$ORIGIN/mcp"

# Codex
codex mcp add m365 --url "$ORIGIN/mcp"
codex mcp login m365

# OpenCode
opencode mcp add m365 --url "$ORIGIN/mcp"
opencode mcp auth m365
```

For Gemini Apps, Gemini CLI (`~/.gemini/settings.json`), Claude, ChatGPT, VS Code, Cursor, Copilot Studio, Microsoft 365 Copilot, Mistral Vibe Work, and Perplexity, see [Connect a client](../clients/index.md).

Have the test member complete sign-in in a browser, tick only **Read** on one service, and ask the client to call `get_me` and `microsoft365_discover` to confirm the account and granted abilities.
