# Deploy and operate m365mcp

This guide targets Azure public cloud and work or school accounts. Use a dedicated resource group and registration. The sequence resolves a dependency between Entra and Azure. Bootstrap creates the application ID that Azure needs. Azure supplies the managed identity and hostname that Entra needs for finalization.

## Preflight

Use a trusted operator workstation with Node.js 26, npm, Azure CLI, Bicep and GitHub CLI. Run the shell examples from the repository root in one Bash session. Set `HOME_TID` and `SUBSCRIPTION` to the approved tenant and subscription GUIDs, `RG` to a dedicated group name, `LOCATION` to the resource group region and `ALERT_EMAIL` to a monitored address. Export `ALERT_EMAIL`.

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

## Existing registrations first

**Before upgrading an existing dedicated registration**, stay signed into its
original home tenant. Verify the subscription and use the current client ID,
sole HTTPS callback and managed identity **principal ID** from the existing
deployment. Set `BASE` to the current public origin. Skip bootstrap.

Before using the general finalize command, inspect the existing application
in Entra. Require exactly one Web redirect URI, `$BASE/callback`. For federation
require exactly one credential named `m365mcp-uami`, with the home-tenant
issuer `https://login.microsoftonline.com/$HOME_TID/v2.0`, subject `$UAMI_OID`
and sole audience `api://AzureADTokenExchange`. Verify that subject against
the deployed identity's principal ID. For secret mode require the original
active secret ID and no federated credentials. Stop on drift before making
changes. Verify the existing registration with tracing disabled. Leave optional
claims already in use by other consumers intact.

```sh
registration=(--tenant-id "$HOME_TID" --client-id "$ENTRA_CLIENT_ID"
  --callback-url "$BASE/callback" --uami-principal-id "$UAMI_OID")
node scripts/setup-entra.ts --verify "${registration[@]}"
```

For an existing secret-backed registration replace only the UAMI option with
`--auth-mode secret --secret-key-id-file "$SECRET_PATH.key-id"` on this call.
Use the original nonsecret ID file. Do not supply a secret value or request a
new secret. Never pass `--approve-scope-additions` for this migration. Stop on
any unexpected permission, credential, callback or owner change. No additional
Graph scopes or admin consent are required.

Existing compact grants and legacy grants with write access must reconnect at the same URL. The changed policy
fingerprint prevents a previous connection from acquiring direct writes.
Refresh the client's tool list after reconnecting. The connection grant
controls subsequent operations. Entra can return previously consented scopes,
which cannot widen the grant. Keep tokens and token responses out of logs.

## 1. Verify images and prepare the runner

Require independent Daybreak Blue and Mythos reviews (Fable if Mythos is unavailable) of the final production
change, including its [threat model](code-mode-threat-model.md), before live
rollout. Record the reviewed main SHA and successful [Publish runtime images](../.github/workflows/publish-sidecar.yml)
run. Export the 40-character commit as `REVIEWED_SHA` and the three bare SHA-256
digests from that run as `SIDECAR_DIGEST_HEX`, `CONTROLLER_DIGEST_HEX` and
`RUNNER_DIGEST_HEX`. Verify anonymous pulls of the approved upstream, sidecar,
controller and runner using an empty Docker configuration. No registry credentials enter the deployment.

Use the approved resource group. Keep any existing identity in its original
region. The dedicated sandbox group in East US 2 has no environment or network
link. Review the resource and its assignments before reusing an existing group.
Never use a shared group.

```sh
export BASE_NAME=m365mcp
export HOME_TID SUBSCRIPTION RG
SANDBOX_GROUP_ID=$(az deployment group create --subscription "$SUBSCRIPTION" \
  --resource-group "$RG" --template-file infra/modules/sandbox-group.bicep \
  --parameters baseName="$BASE_NAME" --query properties.outputs.groupId.value -o tsv)
export SANDBOX_GROUP_ID
```

Use a trusted release principal for the import. Grant temporary Container Apps
SandboxGroup Data Owner (`c24cf47c-5077-412d-a19c-45202126392c`) only at that
group if needed. Record the temporary assignment ID. Before an upgrade, pause
launches using the procedure below, wait for in-flight cleanup and preserve the
prior approved disk ID for rollback. Never share import credentials with a guest.

```sh
# For a new image, unset SANDBOX_DISK_IMAGE first. For a known disk, export
# its ID to recheck the disk without creating another.
disk=$(node scripts/import-runner.ts) && export SANDBOX_DISK_IMAGE="$disk"
```

Stop on error. The script checks the Azure account and all three GitHub workflow
attestations against the reviewed commit. Use a GitHub CLI that supports
[`--deny-self-hosted-runners`](https://cli.github.com/manual/gh_attestation_verify).
The script requires GitHub-hosted builds. It imports the runner by digest through
the pinned SDK and verifies the private disk ID, Ready state, image and startup
command. After an interrupted import inspect group inventory before retrying.
Read back any recovered ID. Remove only the temporary assignment made for this
release, including on failure. Verify removal before opening traffic.

## 2. Bootstrap Entra for a new registration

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

Use the existing service Azure Key Vault. Export only its non-secret
`KEY_VAULT_NAME`, `RG` and `SUBSCRIPTION`. The [parameter file](../infra/main.bicepparam.example)
uses [Key Vault references](https://learn.microsoft.com/en-us/azure/azure-resource-manager/bicep/scenarios-secrets)
so ARM resolves all three secure parameters. Verify the target vault has RBAC,
public network access disabled and template deployment enabled. The deployment
principal needs `Microsoft.KeyVault/vaults/deploy/action`. Never run vault bootstrap
again to retrieve keys. Keep values out of files, shell arguments, environment
variables, CI and logs.

- `master-keys` holds a JSON object mapping key IDs to standard base64-encoded
  32-byte random keys. Preserve the existing keyring and active ID (`v1` on
  the operator deployment).
- `analysis-signing` and `analysis-reconcile` are independent random 32-byte
  values in standard base64. Never reuse a master key.

For a new service provision these once in its vault. Review authorized rotations
before using the latest versions. For a planned keyring rotation add a new
key ID and set `activeKid` to it. Keep previous keys while old grants must
remain usable. To rotate analysis keys, pause and drain, update broker,
controller and cleanup settings together and verify reconciliation before
resuming. Verify fresh revisions or restart every affected replica because
an ACA secret update alone can leave old values in memory.

The proxy uses token-bound AES-256-GCM envelopes and HKDF-SHA384 for stored credentials. Any quantum-resistance claim here concerns symmetric protection at rest. It gives no end-to-end post-quantum transport guarantee. Grant metadata remains queryable.

### Set deployment parameters

Copy [main.bicepparam.example](../infra/main.bicepparam.example) once to `infra/main.bicepparam`. Edit that ignored file before deployment. Replace the sample domain and remove any unused example values.

| Parameter | Operator choice |
| --- | --- |
| `baseName`, `location` | Use a lowercase prefix beginning with a letter, 3–20 characters. Use East US 2 for the deployment. Keep both stable. |
| `identityLocation` | Defaults to `location`. For an existing UAMI, keep its original region on every deployment. |
| `entraClientId`, `sidecarDigest`, `masterKeysJson`, `alertEmail` | Supply `ENTRA_CLIENT_ID`, `SIDECAR_DIGEST_HEX`, the vault reference and `ALERT_EMAIL`. |
| `controllerDigest`, `runnerDigest`, `sandboxDiskImageId` | Use the verified release variables from step 1. |
| `existingMonthlyCostCents` | Export `EXISTING_MONTHLY_COST_CENTS` with a conservative estimate for all other deployment charges. Use a consistent USD basis. |
| `analysisBudgetCents`, `analysisMonthlyLimit` | At most 500 cents and 1,000 attempts before the [headroom calculation](code-mode.md#capacity-and-cost-assumptions). Reserve at least 293 cents even when paused, 294 when enabled. |
| `upstreamDigest` | Use the reviewed default from [main.bicep](../infra/main.bicep). Overrides also take bare SHA-256 hex. |
| `allowedTenants`, `allowedSubjects` | Supply at least one nonempty array. Domains or tenant GUIDs admit all eligible members. For named users only, set `allowedTenants = []` and use `domain/oid` or `tid/oid` strings. The two lists are additive. |
| `allowedCimdClients` | Required. Prefer exact approved HTTPS document URLs. A trailing slash allows a prefix. The example explicitly sets `[]` for open discovery with mandatory user consent. Any eligible client can then request access. Dynamic registration is disabled. |
| `absoluteGrantTtlS` | Zero omits the absolute ceiling. Changing it invalidates existing grants on next use. Consider 2592000 seconds for multi-organization grants. |
| `cosmosMode` | Choose `free-tier` at account creation if the subscription has an unused allocation, otherwise `serverless`. The first uses 400 RU/s each for `sessions/auth_state` and `analysis/leases` with a 1,000 RU/s account cap. Require Strong consistency and restart all clients after changing the account default. Plan a migration for mode changes. |
| `podProfile` | `standard-075` totals 0.75 vCPU and 1.5 GiB. Load-test `small-050` at 0.5 vCPU and 1 GiB before adopting it. |
| `operatorPrincipalId` | Optional object ID for grant administration. Omit for runtime-only access. |
| `monthlyBudget` | Defaults to 5 in billing currency. The actual-cost alert at 100% is advisory. Test its destination and the managed identity activity alerts. |
| `budgetStart` | Before creating the budget, export `BUDGET_START=$(date -u +%Y-%m-01)` once. Save the resulting date in deployment settings and reuse it on every redeployment. For an existing budget, use the original UTC start date in returned `YYYY-MM-01` form. |
| `customDomainStage`, `customDomain`, `cloudflareProxyEnabled` | For the generated hostname keep `none`, empty domain and `false`. For a custom subdomain start with `prepare` and set the hostname without a scheme. |

For the operator rollout preserve `https://m365.novotny.org/mcp`, the bound
certificate, the existing single subject and empty tenant list. Keep
`analysisEnabled = false`, `monthlyBudget = 5`, `existingMonthlyCostCents = 200`
and `analysisBudgetCents = 300`. Preserve the durable ledger pause.

For a retained East US identity use `param identityLocation = 'eastus'`. Verify the original principal ID is unchanged. Review what-if for unexpected replacements and role changes. Never delete a database or recreate the identity to retry. If the required East US 2 resources are unavailable, stop the rollout.

Run validation and provisioning. Use the same deployment name and parameter file for each stage. Stop on any error before reading outputs from a previous run.

```sh
deploy_stack() {
  az deployment group validate --subscription "$SUBSCRIPTION" --resource-group "$RG" \
    --parameters infra/main.bicepparam --output none &&
  az deployment group create --subscription "$SUBSCRIPTION" --resource-group "$RG" --name m365mcp \
    --parameters infra/main.bicepparam --query properties.outputs
}
stack_output() {
  az deployment group show --subscription "$SUBSCRIPTION" --resource-group "$RG" --name m365mcp \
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

The dedicated Entra registration retains the reviewed upstream union of 69
delegated scopes. New connections use only supported tiers. Start with all off,
select only necessary areas and review the displayed Graph permissions.
Read-only tools for some areas require `Files.ReadWrite` or `Tasks.ReadWrite`.
A client receives opaque service tokens. Entra can include previously consented
scopes in the underlying token. The broker checks the selected tools on each
call, including each nested read. An all-read prerequisite applies to optional
subscription metadata. Only IDs and expiration times are returned.

Review [the per-operation matrix](../infra/m365-effects.json). Of 379 names, 167
allow constrained direct reads and three changes execute directly when granted.
The other 209 are withheld. Recordings, transcripts and OneNote pages are
metadata-only. No meeting passcodes, join-link lookup, meeting suggestions
for shared calendars, file downloads, attachment handoffs or arbitrary batches.
The old attachment endpoint remains isolated for existing legacy clients.

Each analysis runs in Azure. The broker projects only the selected mail and
calendar dates and flags. The complete source also reaches the guest. Instruct
clients never to embed secrets, previous results or private text. If Cloudflare
proxying is enabled, Cloudflare terminates TLS and can see submitted content.

## Verify the deployment

Before allowing production use, record the deployment name, reviewed SHA,
image and disk identifiers, region, policy version, rollout stage, access-check
outcome and previous rollback set. Never record keys, credentials, account data
or request bodies. After the temporary import role is gone, run
the read-only access check. It requires sufficient ARM, identity association,
directory and Cosmos role inventory permissions. Supply `OPERATOR_PRINCIPAL_ID` only for Cosmos grant administration.
Set `SANDBOX_OPERATOR_ID` separately to the verified human operator object ID
when the intended SandboxGroup Contributor and Data Owner grants are present
on the group and Data Owner is inherited from the resource group. The verifier
requires exactly these exceptions for that user. Never remove these persistent
assignments as part of temporary import-role cleanup.

```sh
COSMOS_ACCOUNT_ID=$(stack_output cosmosAccountId)
access=(--tenant-id "$HOME_TID" --subscription "$SUBSCRIPTION"
  --sandbox-group-id "$SANDBOX_GROUP_ID" --cosmos-account-id "$COSMOS_ACCOUNT_ID"
  --sidecar-digest "$SIDECAR_DIGEST_HEX" --controller-digest "$CONTROLLER_DIGEST_HEX"
  --runner-digest "$RUNNER_DIGEST_HEX" --sandbox-disk-image "$SANDBOX_DISK_IMAGE")
if [[ -n ${OPERATOR_PRINCIPAL_ID:-} ]]; then
  access+=(--operator-principal-id "$OPERATOR_PRINCIPAL_ID")
fi
if [[ -n ${SANDBOX_OPERATOR_ID:-} ]]; then
  access+=(--sandbox-operator-id "$SANDBOX_OPERATOR_ID")
fi
node infra/test/check-sandbox-access.mjs "${access[@]}" &&
  node scripts/smoke-live.ts --url "$BASE" --aca-fqdn "$FQDN"
```

Compare the **serving revisions** and scheduled job against the approved
deployment inputs in a restricted operator session. Inspect only these
settings. Never export the full environment. Confirm the new revisions
serve all traffic and prior revisions are inactive with no remaining replicas
or revision-specific routes before testing. Do not leave older code able to
serve old grants after cutover.

- Check the broker's `ALLOWED_TENANTS`, `ALLOWED_SUBJECTS` and
  `ALLOWED_CIMD_CLIENTS` for missing or extra entries. Tenant and subject
  lists are additive. An omitted client list means open discovery.
- Confirm broker `ANALYSIS_PAUSED` is the inverse of controller `ANALYSIS_ENABLED`. Check `ANALYSIS_MONTHLY_LIMIT` and
  `ANALYSIS_HEADROOM_CENTS`. Confirm the effective cap matches the approved
  budget after the fixed cleanup reserve. Verify the durable pause state
  separately from the enabled setting.
- Verify the reconciliation job uses the same controller digest, cleanup
  argument, 30-minute schedule, one replica, 105-second timeout and zero
  retries. Check the last execution and alert destination. Leave this
  job active even when analysis is paused. Confirm a scheduled execution
  succeeds after the controller has scaled to zero. A warm or manually
  started job alone cannot establish scheduled cold-start reliability.
  Failure alerts evaluate the previous 15 minutes every minute.

Fail closed on a missing inventory page, unexpected role, active revision,
identity attachment, image, origin, group, disk or ingress port. Review any
inherited or cross-subscription authority outside the operator's inventory.
The smoke test checks TLS, readiness, metadata, the MCP challenge, the unsupported GET stream response, listener
isolation and denial of invalid attachment links. Its anonymous
traversal probe permits 400/404 or the exact independent MCP challenge when
an edge normalizes the path. Direct sidecar tests require 400/404.

Use a synthetic test member and fixtures only for authenticated checks. Verify
both supported client styles in CI, then confirm ordinary release wiring at
the existing URL. Confirm the consent disclosure, cancellation, read-only
sign-in, grant-filtered discovery, authorized reads, denied cross-tool calls and
revocation. If exercising a bounded analysis use synthetic records only. Confirm
the result and cleanup, including cancellation. Never send mail, create data or
use a production user's inbox as a fixture. Record skipped checks and their
reason. Review the first ordinary requests for latency and cost variance.

Verify direct writes only with a synthetic listener in the local test suite.
Check denial without the corresponding connection grant, revocation, duplicate
requests and uncertain outcomes. Never retry an uncertain write as a new request.

## Pause, recover and resume analysis

The emergency stop is a durable conditional update shared by controller
revisions. Use authorized exec on the running private controller. For a
scaled-down app, start the cleanup job to wake it. Wait for successful cleanup
before resuming.

```sh
az containerapp job start -n "$BASE_NAME-reconcile" -g "$RG" --subscription "$SUBSCRIPTION"
controller=(--subscription "$SUBSCRIPTION" -g "$RG" -n "$BASE_NAME-analysis" --container controller)
az containerapp exec "${controller[@]}" --command /app/pause
```

Confirm `Analysis paused`. Discovery and direct operations remain available.
Pause blocks new reservations and launch claims across revisions. A launch
already claimed can still create a guest and running code may finish.
Pause does not cancel in-flight work. Verify cleanup of every lease. Leave the
scheduled job running. Also set `analysisEnabled = false` on emergency
redeployment for defense in depth. Never direct a compact grant to a legacy
listener. If the controller or ledger is unavailable, preserve the fail-closed
state and restore cleanup service first.

Reconciliation runs every 30 minutes. The job allows 60 seconds for the
private controller's readiness endpoint before it signs a single 35-second
cleanup request. The 105-second replica timeout includes startup margin.
This preserves the monthly cleanup reserve. Immediate deletion and the
120-second provider auto-delete are unchanged. A failed deletion can now
wait up to 30 minutes for a scheduled check or longer if cleanup fails. Inspect cleanup failures and overdue
leases immediately. Do not reset counters or discard a lease because time has
passed. Use the [incident procedure](code-mode-threat-model.md#cleanup-incidents)
for ambiguous or auto-deleted instances. Confirm no active leases, incidents,
inventory discrepancies or scans, adequate budget, approved images and a
successful access check. Set `analysisEnabled = true` in the deployed template
before an authorized resume.

```sh
az containerapp exec "${controller[@]}" --command /app/resume
```

Require `Analysis resumed`. A failed cleanup or incomplete inventory blocks
resume. Recheck both client styles after any recovery.

### Shared listener limits

Watch aggregate HTTP 429 counts and failed or throttled operations during
rollout. A Graph throttle can arrive as a tool error inside HTTP 200.
Investigate sustained throttling before raising any limits. Back off affected
reads. Verify uncertain outcomes independently without replaying a write.
Keep payloads, identities and tokens out of monitoring.

The public budget is 600 requests per source and 12,000 total per minute. When either fills, only MCP calls, token exchange, revocation, sign-in callbacks and consent can continue. Each of these routes has a separate allowance of 240 per source and 6,000 total per minute before parsing, counted separately for consent GET and POST. Verified returning requests then share a reserve of 120 per source and 3,000 total. Bound callbacks use their own limit of 60 per source and 600 total. A busy route can still exhaust its own allowance. Health probes are separate.

The proxy allows up to 60 MCP requests per grant per minute and 15 download requests per source per minute. Multiple grants or sources can still exhaust shared capacity. Behind a reverse proxy, callers can share a single source quota if the trusted ingress setting does not match the deployment.

Each pinned upstream counts `/mcp` requests by source IP. Grants using the same listener share its loopback address and **120 requests per 60 seconds**. Only requests reaching that listener count against its limit. Full and Read-Only have separate counters. Each dedicated attachment listener also limits downloads to 60 requests per minute per address. These limits apply in addition to the sidecar quotas. If a listener returns HTTP 429, pause requests to that listener until its window resets. Changing accounts or renewing a grant does not reset the counter.

[CI](../.github/workflows/ci.yml) runs the [listener check](../scripts/test/pinned-upstream.mjs) inside the pinned image with networking disabled, a read-only root and bounded writable log storage. It compares discovery with each permission report, verifies exact tool names, read-only membership and incremental scope assignments, checks Read-Only write rejection, inspects logs with synthetic canaries, and verifies the shared MCP and attachment limits. Listener audit logging and automatic Graph retries must remain disabled on both listeners.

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

Clients can submit their own tokens to `/revoke`. Refresh rotates opaque tokens and extends the 90-day inactivity window. Changing or removing the absolute ceiling requires fresh sign-in. Without an absolute ceiling a stolen refresh token could stay active through repeated use. Entra policy may require sign-in earlier. An Entra `invalid_grant` during renewal invalidates the family. A legacy session can remain cached for up to 60 seconds. Compact calls use authoritative grant checks before dispatch and result release. For suspected compromise, also revoke Entra sessions.

## Upgrade or roll back

Deploy the sidecar, controller, runner disk, access policy, schedule and matching infrastructure together. Keep the prior reviewed compact-capable release set, including disk and immutable digests. Roll back only to a reviewed set that understands the same grant and ledger formats or rejects them. A legacy-only build cannot serve p2 clients. For a first rollout without a compatible predecessor, use the pause control while retaining the compact release. Never restore stale grants or leases.

Announce [the fixed migration cutoff](code-mode.md#connection-migration) and the unavailable operations. Require a new authorization for pending sign-ins and never extend the cutoff. Review coverage and confirm no active legacy grants before removing compatibility code. Record before and after counts without client IDs or identities.

Before rollout and again before the cutoff, inventory active `p1.` grouped
grants with the authorized grant operator. Use [list-grants](#inspect-and-revoke-grants)
without `--catalog` or `PERMISSION_GROUPS` to preserve the version prefix
for each known tenant and account. A per-account list cannot prove global
absence. Reconcile totals with a restricted count of active legacy grants
in the grant store. Review continued need for named tools and revoke
unneeded grants early. Prefer client revocation of individual grants.
Operator revocation affects every grant for that account, including p2.
Confirm reconnection at the same URL and repeat the inventory.

When upgrading an older parameter file, set `allowedCimdClients` explicitly. Preserve the current allowlist or use `[]` to retain open discovery. Allow time for clients to reconnect. Grants from before policy versioning cannot be reused. Changes to the catalog, listener configuration, allowed or discovered scopes, public URL, Entra client ID or guest policy can also require fresh authorization. Restart any sign-in that was in progress. Revoke unwanted grants explicitly before a rollback.

### Review the tool catalog and scope lock

The [digest review workflow](../.github/workflows/upstream-bump.yml) proposes an image change. Review its release changes, routes and tools even when the permission union matches. On an isolated Docker host, use the [CI commands](../.github/workflows/ci.yml) to capture `--org-mode --list-permissions` with and without `--read-only`. Set `FULL_REPORT` and `READ_REPORT` to the two JSON paths.

Regenerate and review the [effect manifest](code-mode.md#operation-coverage) against both pinned tool arrays. Run the [isolated listener test](../scripts/test/pinned-upstream.mjs) with the same digest and pass the compact catalog as `PERMISSION_GROUPS`, as shown in CI. Compare exact tool names and read-only membership against [m365-permissions.json](../infra/m365-permissions.json). Inspect added, removed and altered tools, especially those that accept arbitrary paths or call other tools. Assign each reviewed tool to exactly one level. Update descriptions and incremental scopes, and check the `supersedes` pairs. If the reviewed catalog changes, update the expected counts and any affected assertions in [verify-arm.mjs](../infra/test/verify-arm.mjs). A scheduled proposal can warn about drift. The pull request must pass the exact checks.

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

Review and commit the catalog and any resulting lock changes with the digest. Reconcile partner consent, rerun CI, verify all three attestations and the imported disk, redeploy and repeat [deployment verification](#verify-the-deployment). For rollback, restore the prior reviewed template, catalog, lock and image set and disk while retaining the current secret store. Reconcile actual consent and revoke stale grants separately. Reverting an image cannot withdraw directory permissions.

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
