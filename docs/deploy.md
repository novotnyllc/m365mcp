# Deploy M365 MCP and Scope Ferry

Deploy either broker independently. M365 calls Microsoft Graph. Scope Ferry calls a private Worker. Its sample backend simulates two operations. For another backend, start with [adaptation](scope-ferry.md#adapt-another-mcp-backend).

## Prepare a closed installation

Use a clean, reviewed checkout on Node 26, Bash with pipefail, jq, Cloudflare CLI 1.2 and the locked Wrangler. The secret example uses the standard Unix password store (`pass`). Run from the repository root. Use a private terminal without recording, tracing, debug logging, inherited credentials or project dotenv files. Keep the installation inventory and approval records outside source control.

```sh
set -eo pipefail
set +x
umask 077
export WRANGLER_SEND_METRICS=false WRANGLER_WRITE_LOGS=false
npm ci --ignore-scripts
npm run lint
npm test
npm run build
W=node_modules/.bin/wrangler
```

The build runs Wrangler dry runs. [Cloudflare CLI](https://developers.cloudflare.com/cf/projects/) and Wrangler accept different project formats. Use Wrangler for these JSON configurations and `cf` for independent inspection. Set `CF_PROFILE` and export `CLOUDFLARE_ACCOUNT_ID` from a verified inventory. Check both sessions separately.

```sh
cf auth whoami --profile "$CF_PROFILE" --json
"$W" whoami --account "$CLOUDFLARE_ACCOUNT_ID" --json
```

Require the intended operator, account, zone and effective permissions. Reject unexpected overrides. Limit Worker editing to trusted deployers. Separate DNS cutover and billing access. Check [costs and capacity](operations.md#cost-and-capacity) before provisioning. Reserve unique names, origins, app registrations, SQLite namespaces and key rings for each environment. Stop on existing names, bindings or DNS conflicts until their use and rollback are reviewed.

Begin [Entra setup](setup.md#register-and-review) through registration. Pause before federation. Prepare only the required rows below. For each, set `DIR` to the directory, `WORKER` to the unique deployment name and `FIXTURE` to the private fixture Worker name (empty for M365).

| Order | DIR | Expected resources |
| --- | --- | --- |
| M365 alone | `apps/m365` | `BROKER` → SQLite `M365Broker` |
| Ferry 1 | `scripts/fixtures/backend` | Private verifier, no public hostname |
| Ferry 2 | `apps/scope-ferry` | `BROKER` → SQLite `ScopeFerryAuthority`, `BACKEND` → fixture |

Generate a fresh ignored config beside each source tree. This removes sample variables before supplying the real bindings. Review the entire result against the tracked template. Keep the original migration history. Never reuse a namespace across installations.

```sh
CFG="$DIR/private/wrangler.jsonc"
mkdir -p "$DIR/private"
( set -C
  jq --arg name "$WORKER" --arg service "$FIXTURE" '
    .name=$name | .main=("../" + .main) | del(.vars) |
    .observability.enabled=false |
    if .services then .services[0].service=$service else . end
  ' "$DIR/wrangler.jsonc" > "$CFG"
)
"$W" deploy --dry-run --config "$CFG"
```

Check `workers_dev: false`, `preview_urls: false`, `routes: []`, no other triggers and no unexpected bindings. Both brokers require `ENTRA_OIDC` with RS256 and audience `api://AzureADTokenExchange`. Ferry additionally requires `BACKEND_OIDC` with RS256 and audience `urn:scope-ferry:fixture`, plus `BACKEND.props.gateway` equal to `scope-ferry`. The fixture itself gets neither OIDC binding. Keep previews and alternative ingress disabled throughout.

## Select and verify the Microsoft 365 build

The tracked configuration builds [the mail-only entry](../apps/m365/src/index.ts). Keep this entry available for recovery. The [expanded entry](../apps/m365/src/release.ts) compiles a fixed [selection](../apps/m365/src/release-selection.ts). Binding changes, extra Microsoft permissions and user requests cannot add an operation to either build.

For an approved expanded candidate, run the following after the build above, with `CFG` set to the private **Microsoft 365** config. Keep both configs beside each other so their relative paths resolve. Review all fields again if either changes.

```sh
node apps/m365/scripts/release-policy.mjs --json |
  jq '{scopeUnion,scopeFingerprint,policyFingerprint}'
EXPANDED=apps/m365/private/expanded.jsonc
( set -C
  jq '.main="../src/release.ts"' "$CFG" > "$EXPANDED"
)
"$W" deploy --dry-run --config "$EXPANDED"
```

The first dry run with `CFG` covers recovery. For the expanded deployment set `CFG=$EXPANDED` before upload. Preserve the original config for recovery and keep both aligned on live domain settings. A dry run proves packaging only. Compare the [policy inventory](permissions.md) with the [installer verification](setup.md#expanded-release-checks-and-rollback). Both builds must accept the same reviewed workload scope ceiling. Keep disabled rights out of policy even when the directory grant covers them.

## Supply bindings once per version

Prepare one encrypted secret-manager item per Worker. Store one JSON object of string values. Encode nested JSON as strings. Review names and contents in the secure store. Never put values in arguments, environment variables, files in the checkout or console output.

- Each broker needs `ISSUER` (canonical HTTPS origin), `ENTRA_CLIENT_ID`, `BROKER_KEYS` and `BROKER_POLICY`. Use [the key and policy formats](setup.md#configure-and-qualify-access). Start with policy `{"version":"closed","tenants":{}}`. Omit both `ENTRA_OIDC_ISSUER` and `ENTRA_OIDC_SUBJECT` only during initial identity discovery. A broker without both pins blocks sign-in and renewal and cannot start with invitations. Ferry also needs `BACKEND_APP_ID`.
- The fixture needs `TENANT_ID`, `INVITED_OID`, `BROKER_APP_ID` (Ferry client ID) and `BACKEND_APP_ID` (API ID). Initially omit both identity pins so authorization fails closed.
- Never supply an Entra client secret, user token or Worker assertion. The broker obtains short-lived assertions from the native binding.

For example, with the password-store CLI, set `ITEM` to the entry name. Use a trusted producer that emits only the reviewed JSON on success. The filter requires one nonempty object of nonempty strings. Run this once per initial Worker, in the order above, after reviewing the target. A first deployment or pending Durable Object migration requires a full deploy. [Wrangler secrets](https://developers.cloudflare.com/workers/configuration/secrets/) are additive. Omission cannot remove a stale binding.

```sh
worker_secrets() {
  pass show "$ITEM" | jq -sce '
    select(length == 1) | .[0] | select(type == "object" and length > 0)
    | select(all(.[]; type == "string" and length > 0))'
}
worker_secrets | "$W" deploy --config "$CFG" --secrets-file /dev/stdin
```

Never run the producer by itself. On any error or ambiguous output, freeze changes and inspect the remote state before retrying. A failed command can leave a deployed version.

## Verify identity and bindings

```sh
cf --profile "$CF_PROFILE" workers get "$WORKER" |
  jq '{id,name,subdomain:{enabled:.subdomain.enabled,previews_enabled:.subdomain.previews_enabled},references}'
cf --profile "$CF_PROFILE" workers deployments list --worker "$WORKER" |
  jq '.deployments[] | {id,versions}'
```

Read the **top-level** Worker `id`. Repeat the get by that ID and require the same name and ID. Verify both subdomain flags are false even if URL fields exist. Inspect account custom domains, zone routes, DNS including wildcards and caller references. Expect no public ingress. After Ferry is installed the fixture must have exactly that one Worker caller.

Set `VERSION` to the single version at 100% in the new installation. Check the active deployment against the reviewed upload and migration. A version ID differs from the Worker ID.

```sh
cf --profile "$CF_PROFILE" workers versions get "$VERSION" --worker "$WORKER" |
  jq '{id,main_module,exports,bindings:[.bindings[] |
    {name,type,class_name,namespace_id,service,environment,alg,audience}]}'
```

Compare the deployed version with the reviewed bundle, compatibility date and flags. Verify every module, including guest assets, against the corresponding build where provider download is available. If module identity cannot be established, keep the version closed. Both entries export `M365Broker`, so the class name alone cannot distinguish them. Check the exact existing SQLite namespace on updates and reject unintended migrations. Require the expected secret names, service target, OIDC settings and SQLite exports. Confirm service properties in the reviewed upload. Provider readback may omit `props.gateway`. Treat that as unresolved until an authorized positive fixture call and [SF4 denial checks](security/scope-ferry.md) prove enforcement. Restrict who can create service bindings.

For each broker follow [Worker OIDC identity lookup](https://developers.cloudflare.com/workers/configuration/federated-credentials/oidc-tokens/). Compare deployment output, when present, with `https://oidc.cloudflare.com/accounts/<account-id>` and `worker:<worker-id>` from the verified account and immutable Worker ID. If output is missing use the documented ID lookup and check the account discovery document and JWKS. Stop on disagreement, suffixes or preview identities. Metadata alone cannot prove a successful exchange.

Add each broker’s verified issuer and subject to **that broker’s** secret-manager item as `ENTRA_OIDC_ISSUER` and `ENTRA_OIDC_SUBJECT`. Use exactly the pair supplied to its Entra federated credential. Keep invitations closed, [publish the pinned version](operations.md#publish-a-reviewed-version) and repeat the binding checks.

1. For Ferry, add `BACKEND_OIDC_ISSUER` and `BACKEND_OIDC_SUBJECT` for **Ferry** to the fixture item. Re-select the fixture config, name and item and [publish its pinned version](operations.md#publish-a-reviewed-version). Recheck isolation.
2. Finalize federation for each broker and require an empty follow-up diff. Keep the policy closed while you [choose the Microsoft consent boundary](setup.md#choose-the-authorization-boundary). Either mode supports a single broker invitation. Restrict the invitation list and local rights independently of the directory grant.
   - **Individual consent** — If Microsoft consent must be limited to the invited member, follow [individual consent](individual-consent.md). Obtain external approval for that member alone. As the same signed-in member, run each applicable read-only check with `--verify-consent --consent individual-read`. Require `verifiedConsent: true` and `consentMode: individual-read` with the exact listed grants. The script never writes consent. If only organization-wide approval is available, stop.
   - **Tenant-wide consent** — Only with explicit organization-wide authorization, follow [tenant approval](setup.md#obtain-tenant-approval-separately). Verify with `--verify-consent --consent tenant` and the registered manifest. Use `--manifest mail-read` for the original M365 registration, `--manifest mail` for fixed full mail, `--manifest catalog` for the active catalog or Ferry, or `--manifest release` only for the explicitly reviewed expanded Microsoft 365 selection. A browser return alone cannot confirm consent.
3. Require [both Entra checks](setup.md#verify-registration-and-grants-before-deployment) for each environment before opening invitations. Require `homeRegistrationVerified: true` from the pinned home `--verify-registration` check and `verifiedConsent: true` from the separate `--verify-consent` check in each consuming tenant. The latter cannot detect changes to the home app or federation. Require a separate review before exposing an origin.

## Bind the broker origin

Use a dedicated [Custom Domain](https://developers.cloudflare.com/workers/configuration/routing/custom-domains/) matching the broker issuer exactly. Keep the fixture private. Record the prior DNS record, proxy state, TTL, TLS configuration and verified rollback destination privately. An existing CNAME blocks attachment. Prepare a maintenance window for DNS and certificate delays. Remove only the reviewed conflicting record at approved cutover. Preserve the former origin and certificate.

Set only the broker's private config `routes` to an array like `[{"pattern":"broker.example.org","custom_domain":true}]` with the real hostname. Check the trigger diff before applying. Even the diff dry run reads live state. The pinned Wrangler labels this command experimental.

```sh
"$W" triggers deploy --config "$CFG" --dry-run --show-diff
"$W" triggers deploy --config "$CFG" --show-diff
```

Verify authoritative DNS, TLS hostname and chain, domain ownership by the expected Worker and no other ingress. Check both metadata documents over HTTPS without following redirects. Require the exact issuer, resource `<issuer>/mcp` and matching authorization server. An unauthenticated MCP POST must return 401 with a Bearer challenge pointing to the resource document.

```sh
curl -qfsS "$ISSUER/.well-known/oauth-protected-resource/mcp"
curl -qfsS "$ISSUER/.well-known/oauth-authorization-server"
curl -qsS -D - -o /dev/null -X POST "$ISSUER/mcp"
```

Keep the issuer value private and use only a clean client without credentials. On failure [close and roll back](operations.md#close-and-roll-back). For qualification publish a new policy restricted to the verified test member. For individual read access keep only that invitation and allow only `mail.read` or `fixture.read` as applicable. Exercise delegated redemption and refresh, uninvited and guest denial, withdrawal, [client isolation](clients.md) and the applicable [M365](security/m365.md) or [Ferry](security/scope-ferry.md) checks. Keep unverified capabilities closed. Run multi-user scenarios in a separately authorized test installation.
