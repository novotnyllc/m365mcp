# Deploy and operate m365mcp

This guide targets Azure public cloud and work or school accounts. Use a dedicated resource group and registration. The sequence resolves a dependency between Entra and Azure. Bootstrap creates the application ID that Azure needs. Azure supplies the managed identity and hostname that Entra needs for finalization.

## Preflight

Use a trusted operator workstation with Node.js 26, npm, Azure CLI, Bicep and GitHub CLI. Run the shell examples from the repository root in one Bash session. Set `HOME_TID` and `SUBSCRIPTION` to the approved tenant and subscription GUIDs, `RG` to a dedicated group name, `LOCATION` to a supported region and `ALERT_EMAIL` to a monitored address. Export `ALERT_EMAIL`.

The signed-in user needs permission to manage app registrations, enterprise applications and delegated admin consent, inspect directory memberships and role assignments, read managed identities and inventory Azure roles across home subscriptions. Deployment also needs provider registration, resource creation, Cosmos SQL role management, budgets and alerts. Check the selected tenant and subscription before making changes.

```sh
az login --tenant "$HOME_TID"
az account set --subscription "$SUBSCRIPTION"
az account show --query '{tenant:tenantId,subscription:id}' -o table
npm ci --ignore-scripts
az bicep install --version v0.49.2
az bicep build --file infra/main.bicep
az bicep lint --file infra/main.bicep
node infra/test/verify-arm.mjs
```

After confirming the destination, register `Microsoft.App` and check that `Microsoft.DocumentDB`, `Microsoft.ManagedIdentity`, `Microsoft.Insights` and `Microsoft.Consumption` are available.

```sh
az provider register --namespace Microsoft.App --wait
az group create --name "$RG" --location "$LOCATION"
```

## 1. Obtain the sidecar digest

Use a successful [Publish sidecar](../.github/workflows/publish-sidecar.yml) run on `main` in `novotnyllc/m365mcp`. The workflow runs CI, builds and smoke-tests the linux/amd64 image, pushes it and attests its digest. For an initial release, wait for the push workflow or dispatch it on main. Copy its summary reference into `IMAGE` and verify the provenance against the reviewed commit.

```sh
unset SIDECAR_DIGEST_HEX
gh attestation verify "oci://$IMAGE" --repo novotnyllc/m365mcp \
  --signer-workflow novotnyllc/m365mcp/.github/workflows/publish-sidecar.yml \
  --source-ref refs/heads/main --source-digest "${REVIEWED_SHA:?Set the reviewed main commit SHA}" &&
  export SIDECAR_DIGEST_HEX="${IMAGE##*@sha256:}"
```

Confirm the reference starts with `ghcr.io/novotnyllc/entra-mcp-auth-proxy@sha256:` and the suffix is 64 lowercase hex characters. Check anonymous pull access for both images. The template supplies no registry credentials. A fork that publishes elsewhere must change the workflow owner guard, publication path, attestation verification and Bicep image path together.

## 2. Bootstrap Entra

Review the [scope lock](../infra/m365-scopes.lock.json) before running this command. It is the approved union of 69 delegated Microsoft Graph permissions across **both** organization-mode permission reports. The command can grant tenant-wide admin consent. It requires a real interactive terminal for changes.

```sh
node scripts/setup-entra.ts --phase bootstrap --tenant-id "$HOME_TID" \
  --display-name m365mcp --approve-scope-additions
```

Read the required-permission and home-consent diffs, including privileged additions. Type `APPROVE` only for the intended set. Save the printed `ENTRA_CLIENT_ID` in the deployment environment and export it. For an existing dedicated registration use `--client-id "$ENTRA_CLIENT_ID"` in place of `--display-name`. If replication delays readback, verify what was created and retry against that ID.

Bootstrap sets `AzureADMultipleOrgs`, disables public and implicit flows, removes SPA/native redirects, enables the app-instance property lock and requests `acct` in `optionalClaims.idToken`. A new registration temporarily has no credential or callback. Keep application and enterprise app owners empty or limited to the signed-in operator. Remove unexpected access only after investigating it. The setup checks reject unexpected credentials, app permissions, roles and group memberships. Independently audit subscriptions the operator cannot see.

To resolve named members, add `--subject-domains "$DOMAINS" --upns "$UPNS"` with comma-separated approved domains and UPNs. The operator needs Graph user lookup in each relevant tenant. Copy the printed `ALLOWED_SUBJECTS` pairs into the parameter file as individual strings. `--allowed-tenants` resolves a comma-separated list of whole domains and prints `ALLOWED_TENANTS`. These flags report policy values. Only the deployment parameters enforce access.

## 3. Provision Azure

### Key custody and rotation

On a private machine with tracing disabled, generate a keyring once. Save the entire JSON value in 1Password or another approved secret store before deploying. Use a secure import or pipe to the vault. Avoid command-line literals, shell history, generated parameter JSON, debug output and CI logs.

```sh
set +x
MASTER_KEYS=$(node -e 'console.log(JSON.stringify({k1:require("node:crypto").randomBytes(32).toString("base64")}))')
export MASTER_KEYS
```

Retrieve the saved value for every subsequent deployment. For planned rotation, add a new ID and independent random key, set `activeKid` to the new ID and roll every replica. Keep prior keys while old grants must remain usable. Retiring a key can force reauthorization. Changing an ACA secret alone may leave running processes with old values. Verify a fresh revision or restart before testing.

The proxy uses token-bound AES-256-GCM envelopes and HKDF-SHA384 for stored credentials. Any quantum-resistance claim here concerns symmetric protection at rest. It gives no end-to-end post-quantum transport guarantee. Grant metadata remains queryable.

### Set deployment parameters

Copy [main.bicepparam.example](../infra/main.bicepparam.example) once to `infra/main.bicepparam`. Edit that ignored file before deployment. Replace the sample domain and remove any unused example values.

| Parameter | Operator choice |
| --- | --- |
| `baseName`, `location` | Use a lowercase prefix beginning with a letter, 3–20 characters. Location defaults to the group's region. Keep both stable. |
| `identityLocation` | Defaults to `location`. For an existing UAMI, keep its original region on every deployment. |
| `entraClientId`, `sidecarDigest`, `masterKeysJson`, `alertEmail` | The example reads `ENTRA_CLIENT_ID`, `SIDECAR_DIGEST_HEX`, `MASTER_KEYS` and `ALERT_EMAIL`. |
| `upstreamDigest` | Use the reviewed default from [main.bicep](../infra/main.bicep). Overrides also take bare SHA-256 hex. |
| `allowedTenants`, `allowedSubjects` | Supply at least one nonempty array. Domains or tenant GUIDs admit all eligible members. For named users only, set `allowedTenants = []` and use `domain/oid` or `tid/oid` strings. The two lists are additive. |
| `allowedCimdClients` | Required. Prefer exact approved HTTPS document URLs. A trailing slash allows a prefix. The example explicitly sets `[]` for open discovery with mandatory user consent. Any eligible client can then request access. Dynamic registration is disabled. |
| `absoluteGrantTtlS` | Zero omits the absolute ceiling. Changing it invalidates existing approvals and grants on next use. Consider 2592000 seconds for multi-organization grants. |
| `cosmosMode` | Choose `free-tier` at account creation if the subscription has an unused allocation, otherwise `serverless`. The first uses 400 RU/s with a 1,000 RU/s account cap. Plan a migration for mode changes. |
| `podProfile` | `standard-075` totals 0.75 vCPU and 1.5 GiB. Load-test `small-050` at 0.5 vCPU and 1 GiB before adopting it. |
| `operatorPrincipalId` | Optional object ID for grant administration. Omit for runtime-only access. |
| `monthlyBudget` | Defaults to 5 in billing currency. The actual-cost alert at 100% is advisory. Test its destination and the managed identity activity alerts. |
| `budgetStart` | Before creating the budget, export `BUDGET_START=$(date -u +%Y-%m-01)` once. Save the resulting date in deployment settings and reuse it on every redeployment. For an existing budget, use the original UTC start date in returned `YYYY-MM-01` form. |
| `customDomainStage`, `customDomain`, `cloudflareProxyEnabled` | For the generated hostname keep `none`, empty domain and `false`. For a custom subdomain start with `prepare` and set the hostname without a scheme. |

If regional capacity blocks the first deployment after the UAMI was created, check which resources exist. If neither Cosmos nor the Container Apps environment exists, choose a region with capacity for both. For example, set `param location = 'eastus2'` and `param identityLocation = 'eastus'` in the parameter file to retain the East US identity. Keep the resource group and base name unchanged. Check what-if for unexpected replacements and confirm the UAMI principal ID is unchanged after deployment. If an account or environment already exists, stop and plan a migration. Do not delete the account or recreate the identity to retry.

Run validation and provisioning. Use the same deployment name and parameter file for each stage. Stop on any error before reading outputs from a previous run.

```sh
deploy_stack() {
  az deployment group validate --resource-group "$RG" \
    --parameters infra/main.bicepparam --output none &&
  az deployment group create --resource-group "$RG" --name m365mcp \
    --parameters infra/main.bicepparam --query properties.outputs
}
stack_output() {
  az deployment group show --resource-group "$RG" --name m365mcp \
    --query "properties.outputs.$1.value" --output tsv
}
deploy_stack
```

Record `appName`, `defaultFqdn`, `customDomainVerificationId`, `publicBaseUrl`, `uamiPrincipalId`, `uamiClientId`, `cosmosEndpoint` and `cosmosDatabase`. Only the sidecar receives the master key. All three containers share the pod identity, so a compromised upstream could use the identity's SQL permissions or obtain a federation assertion. Keep the UAMI free of ARM roles, restrict resource group contributors and investigate identity assignment alerts. For stronger isolation, move the upstream to private identity-less compute.

### Bind a custom hostname

Skip this section for `none`. During `prepare` the public origin still uses `defaultFqdn`. For a host like `mcp.example.org` add a CNAME at `mcp` pointing directly to `defaultFqdn` and a TXT record at `asuid.mcp` containing `customDomainVerificationId`. Confirm DNS propagation. Choose one path before setting `customDomainStage = 'bind'` and running `deploy_stack` again.

- **DNS only.** Leave proxying disabled. The template requests an [ACA managed certificate](https://learn.microsoft.com/en-us/azure/container-apps/custom-domains-managed-certificates). Preserve the direct CNAME for issuance and renewal.
- **Cloudflare proxy.** Enable `cloudflareProxyEnabled`. Obtain a [Cloudflare Origin CA certificate](https://developers.cloudflare.com/ssl/origin-configuration/origin-ca/) for the hostname, protect its private key, and export a password-protected PFX. Set the secure `originCertPfxBase64` and `originCertPassword` parameters via `ORIGIN_CERT_PFX_BASE64` and `ORIGIN_CERT_PASSWORD` as shown in the example. Track expiry even for a long-lived certificate. Use proxied DNS and Full (strict) TLS once bound. The template restricts ACA ingress to Cloudflare IPv4 ranges when the flag is enabled, including during preparation. Compare the ranges with [Cloudflare's list](https://www.cloudflare.com/ips-v4/). Binding enables `TRUSTED_PROXY_MODE=cloudflare`. Verify direct origin access is blocked. Cloudflare terminates TLS and can read credentials and traffic. Disable caching and sensitive request logging. Hybrid TLS at the edge would protect only that leg.

Confirm certificate issuance, hostname binding and HTTPS reachability at the final `publicBaseUrl` before continuing.

## 4. Finalize and verify Entra

Use the UAMI **principal ID** for the federated identity credential (FIC). The template separately passes its client ID to the runtime.

```sh
BASE=$(stack_output publicBaseUrl)
FQDN=$(stack_output defaultFqdn)
UAMI_OID=$(stack_output uamiPrincipalId)
registration=(--tenant-id "$HOME_TID" --client-id "$ENTRA_CLIENT_ID"
  --uami-principal-id "$UAMI_OID" --callback-url "$BASE/callback")
node scripts/setup-entra.ts --phase finalize "${registration[@]}"
node scripts/setup-entra.ts --verify "${registration[@]}"
```

Finalization installs the sole Web callback and `m365mcp-uami` credential with audience `api://AzureADTokenExchange`. Verify checks directory state without changing it. Inspect the UAMI's own permissions separately against [the Cosmos module](../infra/modules/cosmos.bicep).

When using the optional Cloudflare proxy, the ingress source list identifies Cloudflare networks shared by many customers. It does not establish which zone forwarded a request. During preparation, the source restrictions already apply and the app still uses ACA forwarding headers. Switch to the bound stage before relying on Cloudflare client addresses. If you need to authenticate your own zone at the origin, deploy a compatible authenticated ingress and verify it separately.

### Monitor both identities

The [Azure activity alerts](../infra/modules/monitoring.bicep) cover assignment and writes on the managed identity resource, including writes to federated credentials on that identity. The `m365mcp-uami` credential used for sign-in lives on the **Web application registration in the home Entra tenant**. The Azure resource alerts do not cover it.

Monitor the application's Entra audit events separately. Route credential additions, changes and removals to a monitored destination. Track owner, callback and consent changes as well. Test this alert path independently of the Azure alerts. Rerun `node scripts/setup-entra.ts --verify "${registration[@]}"` after changes and compare the credential name, home-tenant issuer, UAMI principal ID and audience with the expected values. Verification checks current state and cannot detect a change that was later reversed.

The sidecar emits [security events](standalone-sidecar.md#sign-in-limits-and-security-events) to the console. The default deployment omits a persistent log destination to keep the baseline cost low. For durable auditing, configure an approved destination with restricted access and retention. Keep query strings, client metadata, authorization headers, cookies, request bodies and response bodies out of access logs. Check event delivery before relying on it.

### Off-Azure secret issuance

For a Graph deployment outside Azure, replace the UAMI argument with `--auth-mode secret`. On the initial finalize, add `--secret-file "$SECRET_PATH"` with an absolute, nonexistent path in a private directory. Setup requests a 180-day credential. Check the actual expiry returned by Entra and schedule rotation before that date. The script creates two mode-0600 files. The first contains the secret. Its sibling `$SECRET_PATH.key-id` records the nonsecret Graph credential ID after the secret has been saved.

Import the secret into your vault, confirm it was saved, and remove the temporary secret file. Retain the ID file under operator control. Replace `--secret-file` with `--secret-key-id-file "$SECRET_PATH.key-id"` on subsequent finalize and verify runs. Verification checks the pinned ID and validity period. Use a live sign-in to check the runtime credential. See [standalone credentials](standalone-sidecar.md#register-the-proxy-and-provision-storage).

If issuance fails, stop and inspect the application's password credentials before retrying. If the vault copy or ID cannot be verified, revoke the orphaned credential in Entra, confirm that no credential remains, and repeat issuance with a fresh path. Investigate an unexpected replacement before making changes. Never copy an unknown ID into the pin file to pass verification, or add a second credential as a workaround for failed federation.

## How permission groups work

The [deployment module](../infra/modules/aca.bicep) supplies `PERMISSION_GROUPS` from the [reviewed catalog](../infra/m365-permissions.json). For each client grant, the sidecar validates the selected levels, derives the delegated scopes, filters `tools/list` and checks the exact name on every `tools/call`. A direct call to a hidden tool returns HTTP 403. A [narrower client scope request](standalone-sidecar.md#client-scope-requests) can limit the choices shown.

| Selection | MCP listener | Attachment listener | Access |
| --- | --- | --- | --- |
| All off | None | None | Choose at least one area or cancel. |
| Reads only | `127.0.0.1:3001` | `127.0.0.1:3101` | Selected read tools on the `--read-only` server. |
| Any write, including sending | `127.0.0.1:3000` | `127.0.0.1:3100` | Only tools for the approved levels, even though this server supports every tool. |

All 32 choices start at **None**. Expand a section to review its choices and use **API scopes** to inspect the permissions behind each level. The shortcuts at the top apply to all standard areas. Shortcuts inside a section apply to that section alone. With JavaScript disabled, use the individual controls. Choose **Allow selected access** to approve. The server validates the same rules either way.

| Section | What you can choose separately |
| --- | --- |
| Mail | Your mail and drafts, sending mail, shared mail and drafts, sending from shared mailboxes, mailbox rules and settings |
| Calendars and contacts | Your calendars, shared calendars, contacts, rooms and places |
| Files and sites | Drive files and folders, file sharing, Excel, SharePoint sites, SharePoint lists |
| Notes and tasks | Your OneNote notebooks, SharePoint notebooks, To Do, Planner |
| Teams | Chat messages, channel messages, teams and membership, presence, apps and tabs |
| Meetings and calls | Meetings and webinars, recordings, transcripts, attendance |
| People and groups | Your profile, directory, groups and conversations, group membership |
| Search, downloads and batch requests | Cross-service access, which always requires a separate choice |

Complete the review within ten minutes in the same browser. If you see **Start a new connection**, close that window and reconnect from the client. Do not reuse a callback URL.

### What the shortcuts grant

**All off** clears everything. **Read only** and **Read & write** set the standard areas and clear cross-service access. The numbers below assume the client permits the full catalog.

| Global shortcut | Standard tools | With a separate matching choice under **Across all areas** | Requested Graph scopes in either case |
| --- | ---: | ---: | ---: |
| Read only | 185 | 191 | 38 |
| Read & write | 367 | 379 | 65 |

**Across all areas** offers cross-service search, generic downloads, download links and subscription lookup. Read access requires at least Read in every area that supports it. Write access requires the highest level in every other area, including both sending choices. It also allows subscription changes, upload link requests and `graph-batch`, which can use every permission the Microsoft token carries. Reducing a prerequisite clears the cross-service choice.

Each area's write level includes its reads. **Send mail** and **Send from shared mailboxes** are separate from draft editing. Mail rules can still forward messages, calendar changes can send invitations and group replies can reach other people. Shared mailbox and calendar tools select users by ID, which can include your own account. Drive tools can reach SharePoint libraries. These settings control operations, so the same information can appear in several areas.

The two listeners share one registration. The [69-scope lock](../infra/m365-scopes.lock.json) is the union of their reports. Some read tools need permissions that also allow writes. Excel uses `Files.ReadWrite` and both task groups use `Tasks.ReadWrite`. Granting one group does not enable another group that uses the same scope. Entra can include additional permissions previously consented for the resource. For Graph-level isolation, use a separate registration and deployment with a compatible backend and narrower consent.

### Attachment links

Treat download links as bearer credentials. The public `/attachment` route accepts only GET with a ticket. The issuing listener holds each ticket in memory for one redemption and up to 120 seconds by default. Request another link after expiry, restart or scale-to-zero. Revoking a grant does not recall an issued link. Graph-hosted download URLs have their own lifecycle.

The pinned upstream can return `get-upload-url` links, but this route cannot accept the PUT needed to use them. This limitation applies to proxy-hosted upload links. Other allowed tools can still write files or attachments.

## Verify the deployment

```sh
node scripts/smoke-live.ts --url "$BASE" --aca-fqdn "$FQDN"
```

The script checks TLS, health and readiness, OAuth metadata, anonymous denials, sandbox headers on an invalid download and lack of TCP connectivity to ACA ports 3000 and 3001.

The script sends a literal, anonymous, bodyless `POST /attachment/../mcp`. It accepts a direct 400 or 404. An intermediary may normalize the path to `/mcp`, so this probe also accepts a 401 only when it matches the independently checked `POST /mcp` response. Both must have a single `WWW-Authenticate: Bearer` challenge pointing to `$BASE/.well-known/oauth-protected-resource`, exactly `{"error":"invalid_token"}` as `application/json`, `Cache-Control: no-store` and `X-Content-Type-Options: nosniff`. Redirects, cookies and attachment responses fail the probe.

This result cannot establish whether normalization occurred or whether ingress rejected the raw path. [Direct sidecar tests](../sidecar/test/proxy-security.test.ts) require 400 or 404 before any upstream or storage work. The anonymous smoke check does not verify sign-in, renewal, authenticated path rejection or real attachment handling and ticket replay. Keep those checks separate.

1. Connect a CIMD-capable client to `$BASE/mcp` with a test member. Check the account, client ID and return destination. For a [runtime loopback port](standalone-sidecar.md#client-registration), verify the complete URI. A public client ID cannot identify the app listening on that port. Cancel once and confirm no grant is issued. Confirm an unlisted account and a guest are denied.
2. Start a new connection. Check that all areas start at **None**. Choose **Read only** and approve. With the full catalog available, confirm `list-mail-messages` appears and `send-mail`, `search-query` and `get-download-url` are absent. Try a hidden name with empty arguments and confirm the proxy denies it. Perform a harmless read.
3. Use a separate grant with **Mail and drafts** set to **Read & write**, **Calendars** set to **Read** and everything else off. Check for `create-draft-email` and `get-calendar-view`. Verify `send-mail`, `create-shared-mailbox-draft`, `create-calendar-event` and `graph-batch` remain unavailable.
4. Exercise code exchange and refresh through the client. Check the granted scopes and tool list after refresh. If managed identity federation fails, stop rollout and investigate issuer, subject, audience, tenant policy and replication.
5. In an isolated test context, check both shortcuts and the counts above. Confirm `graph-batch` stays hidden after **Read & write** until you explicitly select write access in **Across all areas**. Check its presence without executing a batch. Verify that using a global shortcut again clears the broad choice.
6. For each listener, approve a test grant with the matching shortcut and **Across all areas** set to at least **Read**. Fetch a test attachment. Check `Content-Disposition: attachment`, `X-Content-Type-Options: nosniff` and sandbox CSP. Verify ticket replay fails. Check that ingress targets only port 8080 and ports 3100 and 3101 remain private. Inspect logs for leaks without copying tokens or ticket URLs.
7. Revoke the test grants, allow for cache expiry and confirm requests fail. Repeat after a cold start and each upgrade.

### Shared listener limits

The public budget is 600 requests per source and 12,000 total per minute. When either fills, only MCP calls, token exchange, revocation, sign-in callbacks and consent can continue. Each of these routes has a separate allowance of 240 per source and 6,000 total per minute before parsing, counted separately for consent GET and POST. Verified returning requests then share a reserve of 120 per source and 3,000 total. Bound callbacks use their own limit of 60 per source and 600 total. A busy route can still exhaust its own allowance. Health probes are separate.

The proxy allows up to 60 MCP requests per grant per minute and 15 download requests per source per minute. Multiple grants or sources can still exhaust shared capacity. Behind a reverse proxy, callers can share a single source quota if the trusted ingress setting does not match the deployment.

Each pinned upstream counts `/mcp` requests by source IP. Grants using the same listener share its loopback address and **120 requests per 60 seconds**. Only requests reaching that listener count against its limit. Full and Read-Only have separate counters. Each dedicated attachment listener also limits downloads to 60 requests per minute per address. These limits apply in addition to the sidecar quotas. If a listener returns HTTP 429, pause requests to that listener until its window resets. Changing accounts or renewing a grant does not reset the counter.

[CI](../.github/workflows/ci.yml) runs the [listener check](../scripts/test/pinned-upstream.mjs) inside the pinned image with networking disabled, a read-only root and bounded writable log storage. It compares discovery with each permission report, verifies exact tool names, read-only membership and incremental scope assignments, checks Read-Only write rejection, inspects logs with synthetic canaries, and verifies the shared MCP and attachment limits. Keep the live checks above for real authentication, Graph access and attachment handling.

## Onboard an external tenant

Give the approved administrator the consent URL printed by finalize or verify through a trusted channel. Confirm the application ID, publisher and permission list independently. Microsoft may warn about an unverified publisher or block a high-risk consent request. Follow tenant review procedures. The callback displays a message only. Verify consent directly in the partner directory.

Have the administrator enable **Assignment required** on the enterprise application and assign named users. Then add the approved tenant or individual pairs to Bicep and redeploy. Prefer pinned pairs and an absolute grant ceiling. Recheck existing grants separately when tightening policy.

Review the [limits of tool-level consent](#how-permission-groups-work) with the administrator, including the effects of broad tenant consent on batch operations.

## Inspect and revoke grants

Cosmos local authentication is disabled. Use `operatorPrincipalId` and redeploy, or have an authorized administrator temporarily assign both existing SQL roles to your operator object ID with `az cosmosdb sql role assignment create`. Assign `SDK account metadata` at account root and `Auth state items` only at `/dbs/sessions/colls/auth_state`. For temporary access, set `ACCOUNT` to the deployed Cosmos account name and `OPERATOR_OID` to the operator object ID. Record both returned assignment IDs.

```sh
sql_target=(--resource-group "$RG" --account-name "$ACCOUNT" --principal-id "$OPERATOR_OID")
az cosmosdb sql role assignment create "${sql_target[@]}" --scope / \
  --role-definition-name "SDK account metadata" --query name -o tsv
az cosmosdb sql role assignment create "${sql_target[@]}" --scope /dbs/sessions/colls/auth_state \
  --role-definition-name "Auth state items" --query name -o tsv
```

Wait for propagation and sign in to Azure CLI as that operator. Set `TID` and `OID` to the affected user's tenant and object GUIDs.

```sh
export COSMOS_ENDPOINT=$(stack_output cosmosEndpoint)
export COSMOS_DATABASE=$(stack_output cosmosDatabase)
node sidecar/src/cli.ts list-grants --catalog infra/m365-permissions.json --tid "$TID" --oid "$OID"
```

Listing returns active grant metadata, including the scopes and access level for each approved area. Check the cross-service choice separately. Two grants with identical Microsoft scopes can have different batch permissions. Use the exact catalog from the granting revision. If its fingerprint differs or the catalog is missing, the CLI reports `catalogRequired` and preserves the encoded selection. The CLI also accepts the deployed `PERMISSION_GROUPS` value in place of `--catalog`. To revoke **all** active grants for that pair, run the following and verify the list is empty.

```sh
node sidecar/src/cli.ts revoke-grants --tid "$TID" --oid "$OID"
node sidecar/src/cli.ts list-grants --catalog infra/m365-permissions.json --tid "$TID" --oid "$OID"
```

Remove temporary SQL role assignments explicitly and remove `operatorPrincipalId` from future deployments. Omitting the parameter alone leaves existing assignments intact.

Clients can submit their own tokens to `/revoke`. Refresh rotates opaque tokens and extends the 90-day inactivity window. Changing or removing the absolute ceiling requires fresh sign-in, including for pending approvals. Without an absolute ceiling a stolen refresh token could stay active through repeated use. Entra policy may require sign-in earlier. An Entra `invalid_grant` during renewal invalidates the family. An independently revoked session can remain cached for up to 60 seconds. For suspected compromise, also revoke Entra sessions.

## Upgrade or roll back

**Deploy the sidecar and the template together.** An image change alone leaves `PERMISSION_GROUPS` unset on a preset-only deployment. The previous consent choices remain in effect. Use the reviewed Bicep module, confirm the active revision has the expected catalog and perform a new sign-in. Do not print the entire environment or copy credentials into logs.

When upgrading an older parameter file, set `allowedCimdClients` explicitly. Preserve the current allowlist or use `[]` to retain open discovery. Allow time for clients to reconnect. Grants from before policy versioning cannot be reused. Changes to the catalog, listener configuration, allowed or discovered scopes, public URL, Entra client ID or guest policy can also require fresh authorization. Restart any sign-in that was in progress. Revoke unwanted grants explicitly before a rollback.

### Review the tool catalog and scope lock

The [digest review workflow](../.github/workflows/upstream-bump.yml) proposes an image change. Review its release changes, routes and tools even when the permission union matches. On an isolated Docker host, use the [CI commands](../.github/workflows/ci.yml) to capture `--org-mode --list-permissions` with and without `--read-only`. Set `FULL_REPORT` and `READ_REPORT` to the two JSON paths.

Run the [isolated listener test](../scripts/test/pinned-upstream.mjs) with the same digest and pass the compact catalog as `PERMISSION_GROUPS`, as shown in CI. Compare exact tool names and read-only membership against [m365-permissions.json](../infra/m365-permissions.json). Inspect added, removed and altered tools, especially those that accept arbitrary paths or call other tools. Assign each reviewed tool to exactly one level. Update descriptions and incremental scopes, and check the `supersedes` pairs. If the reviewed catalog changes, update the expected counts and any affected assertions in [verify-arm.mjs](../infra/test/verify-arm.mjs). A scheduled proposal can warn about drift. The pull request must pass the exact checks.

Compare the scope union separately.

```sh
node scripts/setup-entra.ts --check-scopes \
  --full-permissions "$FULL_REPORT" --read-permissions "$READ_REPORT"
```

This comparison is offline. When the union is unchanged, leave the lock in place and verify existing tenant consent. If the union differs, review the diff first. For an approved scope change, use the following in a controlled deployment window. **It changes the live registration, home admin consent and local lock file.** Review removals as well as additions, especially directory and role-management permissions.

```sh
node scripts/setup-entra.ts --phase finalize "${registration[@]}" \
  --full-permissions "$FULL_REPORT" --read-permissions "$READ_REPORT" \
  --approve-scope-additions
```

If a workflow pushed the digest branch but could not open the PR, rerun it. The updater reuses the branch only when it has one matching digest-only commit based on main. A conflict leaves the branch untouched for inspection.

Review and commit the catalog and any resulting lock changes with the digest. Reconcile partner consent, rerun CI, verify the attested sidecar digest, redeploy and repeat [deployment verification](#verify-the-deployment). For rollback, restore the prior reviewed template, catalog, lock and digest pair while retaining the current secret store. Reconcile actual consent and revoke stale grants separately. Reverting an image cannot withdraw directory permissions.

## Federation break-glass runbook

Treat suspected pod, identity or operator compromise as a potential loss of all grants. Use a clean administrator session. Confirm the affected application, group and Cosmos account. Preserve audit evidence and affected user IDs without exporting credentials. Block access, stop all revisions and remove unauthorized operator access before rebuilding.

Also inventory Microsoft Graph change-notification subscriptions for the affected application and users. Disconnecting the MCP client does not delete subscriptions. Record the affected resources and destinations and [remove unauthorized subscriptions](https://learn.microsoft.com/en-us/graph/api/subscription-delete?view=graph-rest-1.0) through a trusted administrative process. Verify that delivery has stopped. Review durable effects such as mailbox forwarding and file sharing separately.

1. **Delete the FIC** from the Web application's federated credentials. Confirm `m365mcp-uami` is gone. Check for other credentials, changed owners, consent or role drift and unauthorized identity attachments.
2. **Replace the UAMI.** Record its old principal ID. Detach it from all compute, remove both old SQL assignments, delete the compromised identity and recreate it under the template's `<baseName>-identity` name in the same group and region. Confirm both IDs changed.
3. **Restore only the reviewed permissions.** With access still blocked, assign the new principal the two scoped Cosmos roles above. Rerun finalize with the new principal ID and original callback to recreate the sole FIC. Verify the subject, issuer and audience. Ensure no stale roles remain. Avoid duplicate assignments when reconciling Bicep by using the module's deterministic role assignment IDs or letting the clean redeployment provision the roles.
4. **Rotate the master key.** Generate and escrow an entirely new keyring. Remove compromised keys, update `activeKid` as needed and retire all old revisions. Rotate other exposed credentials and certificates too.
5. **Purge authorization state.** With writers stopped, delete and recreate only the dedicated `sessions/auth_state` container from the Cosmos module, or purge all its items. Confirm the partition key, TTL, roles and empty state. This invalidates every local grant. Protect retained backups from reintroducing compromised data.
6. **Explicitly revoke Entra sign-in sessions.** Coordinate immediately with each affected user's home tenant administrator. In that tenant, with appropriate Graph privileges, call [revokeSignInSessions](https://learn.microsoft.com/en-us/graph/api/user-revokesigninsessions?view=graph-rest-1.0) for each verified user object ID. This disrupts other sessions for that user and can take minutes to propagate. [Password resets can leave confidential-client refresh tokens valid](https://learn.microsoft.com/en-us/entra/identity-platform/refresh-tokens). Already issued access tokens may remain usable until expiry.

```sh
az rest --method post --url "https://graph.microsoft.com/v1.0/users/$OID/revokeSignInSessions"
```

Confirm a successful response for each affected user. Redeploy trusted images with the new keyring and identity, refresh the deployment outputs and rebuild the `registration` arguments. Verify the directory, SQL roles, alerts and revision state. Test that old grants fail and fresh sign-in and refresh succeed before reopening access. Require clients to reconnect.
