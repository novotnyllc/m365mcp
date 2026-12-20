# Enroll a closed deployment

Use Node 26, `npm ci --ignore-scripts`, Azure CLI and a private operator terminal. Keep identifiers, review output, approvals and deployment values outside the repository and CI logs. Leave sign-in closed throughout setup. Provision separate resources for each environment.

| Registration | Web callback | Static delegated permissions |
| --- | --- | --- |
| Microsoft 365 startup (`mail-read`) | Microsoft 365 origin + `/oauth/callback` | Graph `openid profile offline_access User.Read Mail.Read` |
| Microsoft 365 mail only (`mail`) | Same Microsoft 365 callback | Startup permissions plus `Mail.ReadWrite Mail.Send` |
| Microsoft 365 current (`catalog`) | Same Microsoft 365 callback | Graph `openid profile offline_access` plus the full delegated union from the reviewed catalog revision |
| Microsoft 365 expanded candidate (`release`) | Same Microsoft 365 callback | Graph `openid profile offline_access` plus the exact delegated union from [the compiled release selection](../apps/m365/src/release-selection.ts) |
| Scope Ferry | Ferry origin + `/oauth/callback` | Graph `openid profile offline_access` and the fixture API's `Fixture.Read Fixture.Write` |
| Fixture API | None | None. Exposes two admin-only delegated scopes at `api://<backend-app-id>` |

Choose the Microsoft 365 row matching the actual registration. The default remains `catalog`. The expanded selection is an offline candidate. Checking its installer input does not activate any Worker operation. Only for an independently reviewed release installation, add `--manifest release` to both Microsoft 365 registration and finalization commands and use it throughout tenant verification. It cannot target Sample Workspace or its API. The `mail-read` and `mail` rows are fixed baselines for existing installations. A mail-only build can have identical `mail` and `catalog` rows. The [active Microsoft 365 catalog](../packages/graph/src/catalog.ts) supplies the default union. The [setup script](../scripts/setup-entra.ts) resolves enabled delegated permission IDs on the intended resource and checks the fixture definitions. Review the catalog revision together with the generated diff. There is no free-form scope option. Run `node --test scripts/setup-entra.test.ts` for the synthetic CLI checks.

## Pin the operator

Use a human operator authorized to manage these dedicated applications and read their service principals, owners, permissions and grants. The Workers need no setup privileges. Use lowercase GUIDs. Verify the account, subscription, tenant and operator object ID against an independent record for this organization.

```sh
az account list -o table
az account show --subscription "$SUBSCRIPTION" --query '{account:user.name,subscription:id,tenant:tenantId,cloud:environmentName}'
```

Use these shell functions in the project root. Set the referenced variables privately. The script checks the enabled subscription, then [requests a Graph token](https://learn.microsoft.com/en-us/cli/azure/account#az-account-get-access-token) for that subscription and validates the tenant and subscription returned by Azure CLI. It uses that one token in memory for the operator check and every directory request, without redirects or account switches. Keep CLI and HTTP tracing off.

```sh
setup_entra() {
  node scripts/setup-entra.ts --subscription "$SUBSCRIPTION" --tenant "$TENANT" --operator "$OPERATOR_OID" "$@"
}
setup_backend() { setup_entra --kind backend --name "$BACKEND_NAME" "$@"; }
setup_ferry() {
  setup_entra --kind ferry --name "$FERRY_NAME" --origin "$FERRY_ORIGIN" --backend-app-id "$BACKEND_ID" "$@"
}
setup_m365() { setup_entra --kind m365 --name "$M365_NAME" --origin "$M365_ORIGIN" "$@"; }
```

## Register and review

For new Entra registrations, use the public display names below. Keep publisher information in the publisher field. Use “Works with Microsoft 365” in compatibility text.

| Variable | Production | Staging |
| --- | --- | --- |
| `M365_NAME` | Productivity Connector | Productivity Connector (Stage) |
| `FERRY_NAME` | Sample Workspace | Sample Workspace (Stage) |
| `BACKEND_NAME` | Sample Workspace API | Sample Workspace API (Stage) |

For an existing registration, retain its verified name and client ID during readback. Any [staging rename](#reconcile-existing-staging-names) requires separate review.

Use distinct canonical HTTPS origins, without paths or trailing slashes. Skip the fixture and Ferry steps for Microsoft 365 alone. For **each** command below first read the JSON diff. Check the target, permissions, callback and any trust against the deployment inventory. Only after approval, repeat that exact command with `--apply "$REVIEWED_DIGEST"`, using its displayed digest. Never pipe a fresh digest into apply. The digest covers the plan and a fingerprint of current consent. Review the grant count and reconcile existing grants independently before enabling federation. The script checks consent again immediately before attaching trust and on readback. Graph offers no atomic transaction across these objects.

1. Run `setup_backend` to create only the API registration. Save the returned `client` as `BACKEND_ID`. Run `setup_backend --client-id "$BACKEND_ID"` to set its identifier URI and create its service principal. Verify v2 access tokens with the optional [acct claim](https://learn.microsoft.com/en-us/entra/identity-platform/optional-claims-reference).
2. Run `setup_ferry` and `setup_m365` separately. Save each returned `client` as `FERRY_ID` or `M365_ID`. Check that all application IDs differ. Expect organizational multitenant confidential Web clients, `acct` in ID tokens, one matching callback each on the app and its [service principal](https://learn.microsoft.com/en-us/graph/api/resources/serviceprincipal), no implicit grant, public client, app roles, passwords or certificates.
3. For Ferry, follow the [private backend deployment order](#scope-ferry-private-backend). Deploy each broker inert with no invitations, routes, previews or workers.dev access. Use different Workers, SQLite Durable Objects, key rings and policies. Pin `ENTRA_CLIENT_ID` to its client ID and `ISSUER` to its own HTTPS origin. Configure the [Workers OIDC binding](https://developers.cloudflare.com/workers/configuration/federated-credentials/oidc-tokens/) as `ENTRA_OIDC`, algorithm `RS256`, audience `api://AzureADTokenExchange`. Record the **deployed** issuer and subject printed at deployment. Independently compare the account and Worker IDs with the intended resources. Never paste a token. The issuer must be `https://oidc.cloudflare.com/accounts/<account-id>` and subject exactly `worker:<worker-id>`. Reject preview suffixes, copied subjects and guessed names. While the policy is still closed, set each broker’s `ENTRA_OIDC_ISSUER` and `ENTRA_OIDC_SUBJECT` to its own verified pair. [Publish and verify the pinned version](deploy.md#verify-identity-and-bindings).
4. Review and apply each finalization separately. Expect only creation of the corresponding service principal and one [federated credential](https://learn.microsoft.com/en-us/graph/api/resources/federatedidentitycredential). Repeat all finalization commands without `--apply` and require `changes: []` on each.

```sh
setup_ferry --client-id "$FERRY_ID" --issuer "$FERRY_CF_ISSUER" --subject "$FERRY_CF_SUBJECT"
setup_m365 --client-id "$M365_ID" --issuer "$M365_CF_ISSUER" --subject "$M365_CF_SUBJECT"
```

Directory replication can delay readback. On any failure stop and inspect the exact objects in Entra before retrying. Recover a missing client ID from the dedicated registration and audit trail. Never repeat a create blindly. The script refuses an existing name during bootstrap, ambiguous results and unexpected trust or scope drift. It cannot repair an existing registration or roll back a partial write. Freeze other writers during review and apply.

## Reconcile existing staging names

Skip this step unless an existing dedicated staging registration needs its new title. Freeze directory changes and verify the old name, application (client) ID, application object ID and home enterprise application object ID independently. Use the pinned member operator and the usual finalization arguments. Keep the name variables set to the exact **old** names for the first pass.

| Kind | Accepted legacy stage name | Target |
| --- | --- | --- |
| `m365` | M365 MCP Cloudflare Stage | Productivity Connector (Stage) |
| `ferry` | Scope Ferry Cloudflare Stage | Sample Workspace (Stage) |
| `backend` | Scope Ferry Fixture Stage | Sample Workspace API (Stage) |

The corresponding title with the older `(Staging)` suffix is also accepted. Run a **read-only preview** for one pair at a time. Use the exact registered manifest for each Web client. The example assumes a startup Microsoft 365 registration.

```sh
setup_m365 --client-id "$M365_ID" --issuer "$M365_CF_ISSUER" --subject "$M365_CF_SUBJECT" \
  --manifest mail-read --rename-stage --application-object-id "$M365_OBJECT_ID" --principal-object-id "$M365_SP_ID"
setup_ferry --client-id "$FERRY_ID" --issuer "$FERRY_CF_ISSUER" --subject "$FERRY_CF_SUBJECT" \
  --manifest catalog --rename-stage --application-object-id "$FERRY_OBJECT_ID" --principal-object-id "$FERRY_SP_ID"
setup_backend --client-id "$BACKEND_ID" --rename-stage --application-object-id "$BACKEND_OBJECT_ID" --principal-object-id "$BACKEND_SP_ID"
```

Require only `displayName` changes on the pinned [application](https://learn.microsoft.com/en-us/graph/api/application-update) and [service principal](https://learn.microsoft.com/en-us/graph/api/serviceprincipal-update). Check both names, the grant count and fingerprint, trust, tags and delegated manifest before approving that pair's digest. Grants for another individual block the rename. The script rereads the objects and skips the second PATCH if Entra synchronized the name. On interruption, inspect both objects, repeat the preview and review any remaining change separately. Require an empty diff with the original arguments and independently confirm both new names. Then update the private name variables and inventory. Never combine this step with a permission change or consent action.

## Choose the authorization boundary

An administrator can approve the entire reviewed delegated union **once per client application in each tenant**. That approval can cover an organization while the broker admits only one invited member. Keep the invitation list restricted to the intended member. Users still choose local rights from Off for each new connection. Only the selected scopes are requested at sign-in. A broader returned token gives no additional local rights.

If authorization itself must be limited to one member, use [individual consent](individual-consent.md) instead. For tenant consent proceed to [admin approval](#obtain-tenant-approval-separately) unless you are expanding an existing registration.

## Upgrade an existing Microsoft 365 registration

Use this procedure for a fully configured tenant-approved installation. Keep the [individual grant procedure](individual-consent.md) separate. Skip this section for new registrations. A staged name change must complete independently first.

1. Pin the intended build and review its [active catalog](../packages/graph/src/catalog.ts) or [expanded selection](../apps/m365/src/release-selection.ts) and [delegated permissions](https://learn.microsoft.com/en-us/graph/permissions-reference). For example, moving from startup to mail only adds `Mail.ReadWrite` (create, modify and delete messages) and `Mail.Send` (send as the user). A broader build can add more. Review each operation and scope before proceeding.
2. Qualify the expanded `reviewed` ceiling on **both serving and rollback builds** before new consent. Keep `approved` and `rights` within their previously verified settings and the target build’s catalog. For startup, these are `User.Read` and `Mail.Read`, and only `mail.read`. For an unchanged local contract, verify the original grant can renew and read when Microsoft includes additional reviewed scopes. If the [mail revision changed](permissions.md#maintaining-consent), test retirement of the old read-only grant and reconnect before checking reads. An old ceiling can cause the broker to retire the grant.
3. Preview with the original finalization pins. Use `--upgrade-from mail` instead if the existing registration and tenant grant match the complete mail-only row.

   ```sh
   setup_m365 --client-id "$M365_ID" --issuer "$M365_CF_ISSUER" --subject "$M365_CF_SUBJECT" --upgrade-from mail-read --consent tenant
   ```

   The example targets the active catalog. To review an expanded candidate instead, append `--manifest release`. For a subsequent expansion from an already verified release, use the prior home tenant’s saved `manifestFingerprint` from a successful `--verify-consent` with `--manifest release`. The installer recovers the previous union from the exact tenant grant. No scope list or manifest file is accepted.

   ```sh
   setup_m365 --client-id "$M365_ID" --issuer "$M365_CF_ISSUER" --subject "$M365_CF_SUBJECT" \
     --manifest release --upgrade-from release --prior-manifest-sha256 "$PRIOR_MANIFEST_SHA256" --consent tenant
   ```

   Match `previous` against the exact prior grant. Review **every** entry in `resources` (the entire proposed union), `additions` (the new permissions that will need approval) and `changes` (the resolved delegated IDs). Expect one [application PATCH](https://learn.microsoft.com/en-us/graph/api/application-update) to `requiredResourceAccess`, or no change if already registered. The script rejects removals, duplicate IDs, unrelated drift and manifests exceeding Microsoft's registration or [delegated grant](https://learn.microsoft.com/en-us/graph/api/resources/oauth2permissiongrant) limits.

4. Only after review, repeat the same command with `--apply "$REVIEWED_DIGEST"` for a pending change. The script compares trust and the grant fingerprint before writing and on readback. It never writes consent. Repeat without `--apply` and require an empty diff while the original grant remains in place.
5. Obtain the separate approval below with the same target, `--manifest catalog` or `--manifest release`. When a prior expanded tenant grant remains in place, include its `--prior-manifest-sha256` on the read-only preparation command. Omit the prior pin after the grant changes. Until each tenant passes `--verify-consent` for that union, keep additions disabled. After approval, omit `--upgrade-from`, record the verified `approved` list privately and enable only reviewed local rights. Users still choose new rights and approve each proposed effect.
6. To roll back, keep the expanded `reviewed` list, restore the qualified recovery build and local restrictions, and check renewal for surviving rights and denial of disabled operations. Follow [contract recovery](recovery.md#recover-after-a-contract-change) for retired choices. Review upstream consent separately with the tenant administrator.

### Expanded release checks and rollback

Use the [expanded and recovery entries](deploy.md#select-and-verify-the-microsoft-365-build) from the qualified checkout. Copy the reviewed inventory’s `delegatedScopes` into the per-tenant `reviewed` ceiling on both. Include the three identity scopes in registration and consent verification. Exclude them from local workload lists. Compare the complete `scopeUnion` to the proposed registration. Record the separate `policyFingerprint` for changes to operations even when the Microsoft permissions stay the same.

Keep the approved inventory and each tenant’s explicit JSON policy separately. A full catalog can exceed one Worker secret. For the pinned expanded entry, [stage the exact secret map](deploy.md#stage-the-exact-secret-map) with `FORMAT=packed` when needed. The codec binds a precise sorted ID list and release snapshot. A bit represents exactly one explicitly listed ID. It cannot add new rights on upgrade, authorize JavaScript, or replace user consent. Packing is reversible and provides no confidentiality. Keep both representations private.

For an expanded build, both plain and packed policies require every right ID to exist in the target inventory. Limit `approved` to verified workload scopes present in both the target inventory and `reviewed`. Before switching builds, explicitly remove retired IDs and out-of-catalog approvals from the target policy, even for a partial selection. Either mismatch stops activation. Keep the full directory consent record separately.

Only plain policy can retain extra bare workload names in `reviewed` across builds. Use this to prepare for new consent or to accept existing tokens on rollback. These entries alone never request scopes, approve an operation or restore a withdrawn choice. Packed policy requires the entire ceiling to belong to its pinned inventory. If the plain policy exceeds the staging limit, qualify a smaller explicit selection or close invitations. Keep the reviewed ceiling intact for surviving grants.

For each upgrade, recheck the explicit policy against the new inventory, increment its version and regenerate from that policy with the target checkout. Never copy a packed value across differing catalogs. Before cutover qualify a **plain** recovery policy with the same Worker, Durable Object namespace, key ring and identity pins. For a surviving mail invitation retain the wider reviewed workload ceiling and restrict approved scopes and rights to the intended subset. If compatibility is uncertain use a new plain policy with empty `tenants`. Publish the recovery code and its policy together, activate the authority, and verify renewal for retained access and denial of retired grants even after reopening. Follow [closed rollback](operations.md#close-and-roll-back) for emergency recovery. No storage migration or directory grant change is required to change the representation.

Record `scopeFingerprint` for comparison across builds. It is SHA-256 of the JSON array of sorted scope names including the three identity scopes. The separate `manifestFingerprint` also binds the tenant, origin, client and owner, service principals, Graph application and permission IDs. Save it for the next upgrade **only** after the home registration and full tenant consent both verify. A preview digest authorizes only its exact registration diff. Keep the consent fingerprint to detect grant replacement.

| Directory state | Required check | Serving and rollback policy |
| --- | --- | --- |
| Existing approval | Verify the prior manifest with its pinned build | Qualify the expanded `reviewed` ceiling on both builds. Retain only prior `approved` and `rights` supported by each build. |
| Registration expanded, grant unchanged | Verify prior consent still succeeds and expanded verification fails | Keep additions disabled. Never grant a right based on a returned extra scope. |
| Expanded tenant grant | Require complete new verification in each tenant | Permit only individually selected operations within local policy. Existing grants can lose obsolete rights and never acquire additions automatically. |
| Serving build reverted | Verify wider consent using the expanded installer and test renewal on the rollback build | Keep the wider reviewed ceiling and restore the prior local restrictions. No automatic directory downgrade. |
| Missing or clipped grant, changed identity or unexpected permission | Stop and reconcile the verified directory state | Remove affected local access. Do not generate a replacement fingerprint from drift. |

## Verify registration and grants before deployment

Keep invitations closed until you have **both** current checks for the same client, broker origin, home tenant and reviewed build. Repeat after changes to the registration, federation, consent or deployment. Keep the output private.

1. In the application’s **home tenant**, use the pinned finalization arguments with `--verify-registration` and the exact **registered** manifest. Use `mail-read`, `mail`, `catalog` or `release` as appropriate for Microsoft 365. Ferry uses `catalog` even for an individual read grant. These read-only commands cannot apply changes or generate consent links.

   ```sh
   setup_m365 --client-id "$M365_ID" --issuer "$M365_CF_ISSUER" --subject "$M365_CF_SUBJECT" --verify-registration --manifest mail-read
   setup_ferry --client-id "$FERRY_ID" --issuer "$FERRY_CF_ISSUER" --subject "$FERRY_CF_SUBJECT" --verify-registration --manifest catalog
   ```

   Require `verification: home-registration-only`, `homeRegistrationVerified: true` and `changes: []`. Check the application manifest, callback, home service principal and exact federated issuer, Worker subject and audience against the inventory. This result can succeed before anyone grants consent.

2. In **each consuming tenant**, including the home tenant when it uses the app, run `--verify-consent` for the intended [tenant grant](#obtain-tenant-approval-separately) or [individual grant](individual-consent.md). Require `verification: delegated-grants-only`, `verifiedConsent: true`, the intended consent mode and exact grants. Match `homeTenant` to the registration’s tenant. Check the local `servicePrincipalId` against that tenant’s inventory. It can differ from the home service principal.

   The grant check reads the local service principal, its reply URLs and delegated permissions. It deliberately reports `homeRegistrationVerified: false` because it skips the home application and its federation. Existing grants can survive changes to either. A successful grant check or a matching manifest fingerprint alone cannot qualify a deployment.

If either result is missing, stale or inconsistent, stop and reconcile before opening access. For a narrower individual grant, compare it with the approved member permissions within the registered manifest.

## Obtain tenant approval separately

Prepare each Web client separately in its home tenant with the pinned setup operator. The fixture API needs no separate approval as a client. Keep other directory writers paused. Choose the manifest deliberately. Use `mail-read` for startup, `mail` for a fixed mail-only registration, `catalog` for the active build or `release` for the exact reviewed expanded build. Replace `mail-read` in both examples below with that selection. Ferry always uses `catalog`.

```sh
setup_m365 --client-id "$M365_ID" --issuer "$M365_CF_ISSUER" --subject "$M365_CF_SUBJECT" --prepare-admin-consent --manifest mail-read
setup_ferry --client-id "$FERRY_ID" --issuer "$FERRY_CF_ISSUER" --subject "$FERRY_CF_SUBJECT" --prepare-admin-consent --manifest catalog
```

For an expanded Microsoft 365 upgrade, after the registration diff is empty, use the following pair in the home tenant. Run the first command before the administrator decision and the second after it. When upgrading a previous expanded grant, append its verified `--prior-manifest-sha256` value to the first command while the old grant remains.

```sh
setup_m365 --client-id "$M365_ID" --issuer "$M365_CF_ISSUER" --subject "$M365_CF_SUBJECT" --prepare-admin-consent --manifest release
setup_entra --kind m365 --origin "$M365_ORIGIN" --client-id "$M365_ID" --verify-consent --consent tenant --manifest release
```

Review the whole union in a single administrator decision per tenant for this client. Skip a new decision on verified `already-approved`. Recheck after any expansion. A rollback to the mail entry still uses the expanded installer and grant for readback.

On delegated grant readback the installer accepts leading and trailing ASCII spaces. It requires one space between scopes and rejects duplicates. Never repair grant text by hand to pass verification.

Only the pinned home preparation checks the registered permissions, callback and Worker trust. The separate grant command checks consent in the selected tenant. Complete [both deployment checks](#verify-registration-and-grants-before-deployment) after approval.

- `already-approved` with `verifiedConsent: true` means Graph returned the exact tenant grants. Skip the prompt.
- `approval-required` means the administrator needs to approve this application. `upgrade-required` means the registered permissions have expanded beyond a verified mail or expanded grant.
- For either pending status, an interactive private terminal outside CI prints `adminConsentUrl`. Use the link only with the reviewed broker version that handles the `admin.` return state. Do not send, log or bookmark the URL. If the deployment lacks that handler, use the portal below.

For a Sample Workspace installation restricted to one member’s read grant, keep the [individual check](individual-consent.md#authorization-and-verification) instead of requesting tenant approval. Its application can register both fixture permissions while the member holds only the three Graph identity scopes and `Fixture.Read`. Recheck that narrower authorization and the unchanged application manifest after a rename. A Productivity Connector upgrade must leave both Sample Workspace resources unchanged.

The administrator opens the link and confirms the intended directory, publisher, client and **entire** delegated permission list. Stop on any mismatch. The [Microsoft v2 admin consent request](https://learn.microsoft.com/en-us/entra/identity-platform/v2-admin-consent) uses the tenant GUID, exact client ID, registered callback and `https://graph.microsoft.com/.default`. This [static consent request](https://learn.microsoft.com/en-us/entra/identity-platform/scopes-oidc#the-default-scope) covers all permissions configured on that client across resources, including both Ferry resources. It does not select every Graph permission. The return page only directs the operator back to verification. Neither the state nor any browser response authorizes access.

For a portal fallback use [Microsoft Entra admin center](https://learn.microsoft.com/en-us/entra/identity/enterprise-apps/grant-admin-consent#grant-tenant-wide-admin-consent-in-enterprise-apps-pane). Choose the intended directory, then **Enterprise apps → All applications**. Match the client ID and enterprise application object ID (`servicePrincipalId`). Under **Security → Permissions**, review the same union and select **Grant admin consent**. Use this path for another tenant after provisioning its enterprise applications and independently matching the home registration. The service principal object IDs differ by tenant.

Immediately repeat the pinned preparation in the home tenant. For home tenant consent require `already-approved`, `homeRegistrationVerified: true`, `verifiedConsent: true`, an empty diff and matching IDs. For a customer tenant, verify the registration at home and repeat the operator and grant checks in the customer tenant. Home tenant consent is independent of customer approval.

```sh
setup_entra --kind m365 --origin "$M365_ORIGIN" --client-id "$M365_ID" --verify-consent --consent tenant --manifest mail-read
setup_entra --kind ferry --origin "$FERRY_ORIGIN" --client-id "$FERRY_ID" --backend-app-id "$BACKEND_ID" --verify-consent --consent tenant --manifest catalog
```

Record the verified manifest and approved ceiling privately. A second approval is needed only for a changed required union or missing consent. A regrant can replace earlier tenant permissions, so verify **all** resources after every change. Individual grants cannot substitute for tenant consent. Leave additions disabled until verification succeeds. If approval is denied, retain previously verified access only while its grant remains valid. Reduce local policy immediately on withdrawal.

## Scope Ferry private backend

1. Keep Ferry closed to clients during installation or upgrade. Deploy the `fixture-v2` verifier first with no public routes, previews or workers.dev access. Set `TENANT_ID`, `INVITED_OID`, `BROKER_APP_ID` (Ferry) and `BACKEND_APP_ID` (API). It denies access while either Worker identity pin is absent.
2. Deploy Ferry with the same API ID and its private `BACKEND` binding to the fixture. Keep `props.gateway` set to `scope-ferry` and restrict who can create bindings. A sibling can copy those properties. Give only Ferry a second [Workers OIDC binding for your own backend](https://developers.cloudflare.com/workers/configuration/federated-credentials/oidc-tokens/), `BACKEND_OIDC`, using `RS256` and audience `urn:scope-ferry:fixture`. Keep `ENTRA_OIDC` separate.
3. Pin the deployed Ferry account issuer and exact production Worker subject reported during deployment as `BACKEND_OIDC_ISSUER` and `BACKEND_OIDC_SUBJECT` on the fixture. Redeploy it. Verify its account JWKS is reachable. Repeat the [SF4 ingress checks](security/scope-ferry.md) with the same delegated bearer and identical binding properties on a sibling. Restrict testing to authorized synthetic accounts.
4. Open access only after both deployments enforce `fixture-v2`. The contract change retires existing fixture grants. Verify old access and refresh tokens fail, then reconnect and approve new choices. For rollback, close access and retain the Worker identity checks on both sides.

## Pin the tenant name before opening sign-in

Client enrollment reads [the organization's ID and display name](https://learn.microsoft.com/en-us/graph/api/organization-list) through the authenticated operator. The response must have exactly one directory with the pinned tenant ID and a readable name of at most 128 characters. A GUID, missing name, control character or direction override blocks enrollment. This requires no new permissions on either client application.

After verifying consent, repeat the matching `--verify-consent` command with `--show-tenant-label` in a private, unrecorded terminal. This example checks the startup manifest.

```sh
setup_entra --kind m365 --origin "$M365_ORIGIN" --client-id "$M365_ID" --verify-consent --consent tenant --manifest mail-read --show-tenant-label
```

Compare `tenant` and `tenantLabel` with the tenant ID and actual directory name in the Entra admin center. Stage that exact name privately as `BROKER_POLICY.tenants[tenantId].label` for the matching tenant only. Use a JSON serializer and a native Worker secret binding. Keep the name out of shell arguments, traces, logs, CI and source control. The explicit display option requires a private terminal and successful verification. Ordinary verification omits the label.

Repeat for each client and each enrolled tenant using that tenant's authenticated operator. Keep sign-in closed on any mismatch or lookup failure. Never substitute an application name, domain or GUID. Recheck on a directory rename, increment the policy version and verify the name displayed before the user chooses permissions.

## Configure and qualify access

- Use native Worker secret bindings. Generate independent random 32-byte keys privately. `BROKER_KEYS` holds an `active` key ID and a `keys` map from ID to unpadded base64url key. Follow [key rotation](operations.md#rotate-storage-keys) before retiring an old key. Activation rewrites broker records but other encrypted data can still depend on the old key. Follow [recovery](recovery.md) for compromise.
- Begin with `BROKER_POLICY` set to `{"version":"closed","tenants":{}}`. After approval, add only the invited organization's tenant GUID and **one** verified member object ID. Require positive membership evidence (`acct=0`). Use this synthetic shape for Microsoft 365. For individual Ferry read access use only `Fixture.Read` in both scope lists and `fixture.read` in rights. Add `Fixture.Write` and `fixture.write` only after separate authorization and verification. Increment the private policy version on every change.

```json
{
  "version": "staging-1",
  "tenants": {
    "11111111-1111-4111-8111-111111111111": {
      "label": "North Example",
      "invited": ["22222222-2222-4222-8222-222222222222"],
      "approved": ["User.Read", "Mail.Read"],
      "reviewed": ["User.Read", "Mail.Read", "Mail.ReadWrite", "Mail.Send"],
      "rights": ["mail.read"]
    }
  }
}
```

`reviewed` bounds possible resource scopes, `approved` records administrator approval, and `rights` limits selectable operations. Users start with choices off. To cut off a lost connection, withdraw the invitation, activate the authority and verify denial of **all** that member's grants on this deployment. Local client deletion alone may leave grants valid.

Use separate [custom domains](https://developers.cloudflare.com/workers/configuration/routing/custom-domains/) for the two brokers. Review DNS ownership, conflicting records, TLS and a rollback target before binding each origin. Keep alternative ingress disabled. Verify the resource is exactly the issuer plus `/mcp`. Check the reviewed Codex client ID `https://chatgpt.com/oauth/codex/client.json`, S256 and the exact loopback callback `http://127.0.0.1:<port>/callback` or `http://localhost:<port>/callback`. Never add those client redirects to Entra. Before opening access, test a real delegated redemption and refresh from each intended authority, rejection of guests and uninvited users, revocation and attempted direct fixture access. Synthetic setup checks cannot establish live federation or tenant consent.

### Operator connection check

Use **Connection check** to verify an operator-initiated MCP connection independently of a host application. This public native client can use all permissions you select. Its grant expires at most two hours after code exchange, even if refreshed. Access tokens last up to 15 minutes and never outlive the grant.

The broker pins **Connection check** separately. Verify that its exact ID is the canonical HTTPS issuer plus `/clients/connection-check.json`. A GET there returns that ID and name, `application_type` of `native`, token authentication `none`, response type `code`, grants `authorization_code` and `refresh_token`, and scope `mcp`. The single registered redirect is `http://127.0.0.1/callback`. The runtime redirect must supply an explicit port from 1 to 65535. The broker matches the entire runtime redirect on exchange and requires S256 and the same MCP resource. No additional Entra redirect or registration is needed.

Public client IDs do not authenticate the process that initiated a request. Continue only when you started this check, the origin and client match, and the account and permissions are correct. Start with the least access needed. Keep credentials in memory and revoke the check's own grant when finished.

Both client IDs are static. The broker never fetches caller-selected documents. On upgrade, restart pending sign-ins and approvals. Previously authorized Codex grants remain subject to current policy. Rolling back to the single-client broker retires Connection check grants during activation. Upgrading again requires fresh consent for those grants.
