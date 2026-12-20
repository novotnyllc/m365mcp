# Deploy M365 MCP and Scope Ferry

Deploy either broker independently. M365 calls Microsoft Graph. Scope Ferry calls a private Worker. Its sample backend simulates two operations. For another backend, start with [adaptation](scope-ferry.md#adapt-another-mcp-backend).

## Prepare a closed installation

Use a clean, reviewed checkout on Node 26.15.0, Bash with pipefail, jq, Cloudflare CLI 1.2 and the locked Wrangler. The secret example uses the standard Unix password store (`pass`). Run from the repository root. Use a private terminal without recording, tracing, debug logging, inherited credentials or project dotenv files. Keep the installation inventory and approval records outside source control.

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

The build runs Wrangler dry runs for the tracked entries. It does not prove that a private configuration produces the reviewed artifact. [Cloudflare CLI](https://developers.cloudflare.com/cf/projects/) and Wrangler accept different project formats. Use Wrangler for these JSON configurations and `cf` for independent inspection. Set `CF_PROFILE` and export `CLOUDFLARE_ACCOUNT_ID` from a verified inventory. Check both sessions separately.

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
    .routes=[] | .observability.enabled=false | .logpush=false |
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
  jq '{scopeUnion,snapshotFingerprint,scopeFingerprint,policyFingerprint}'
EXPANDED=apps/m365/private/expanded.jsonc
( set -C
  jq '.main="../src/release.ts"' "$CFG" > "$EXPANDED"
)
"$W" deploy --dry-run --config "$EXPANDED"
```

The first dry run with `CFG` covers recovery. For the expanded deployment set `CFG=$EXPANDED` before upload. Preserve the original config for recovery and keep both aligned on live domain settings. A dry run proves packaging only. Compare the [policy inventory](permissions.md) with the [installer verification](setup.md#expanded-release-checks-and-rollback). Both builds must accept the same reviewed workload scope ceiling. Keep disabled rights out of policy even when the directory grant covers them.

## Qualify a signed archive

Work from a clean checkout at the approved full commit `SHA`. Verify the signer against an independently maintained SSH allowed-signers file at the absolute path `SIGNERS`. Use the reviewed Node and locked package versions. Seed the npm cache with the install above. Keep authentication, environment files and credentials out of the build. Record the following for **each** artifact, including the recovery build.

| EDITION | Private config entry relative to its directory |
| --- | --- |
| `mail` | `../src/index.ts` under `apps/m365/private` |
| `expanded` | `../src/release.ts` under `apps/m365/private` |
| `scope-ferry` | `../src/index.ts` under `apps/scope-ferry/private` |
| `backend` | `../index.ts` under `scripts/fixtures/backend/private` |

Set `CFG` to the corresponding private config. Compare it field by field with the approved changes to the tracked template. Check name, entry, compatibility flags, observability, routing, service targets and properties, OIDC audiences, migrations, program settings and absence of extra bindings. Have the reviewer pin its SHA-256 as `CFG_SHA256` before building. Do not accept a digest computed from an unreviewed file at deployment time. Choose a new absolute output path `OUT` under an existing private directory outside the checkout for each build.

Set `APPROVAL=-` for mail, Scope Ferry and the backend. For the expanded edition, take **three independently approved values** from the reviewed [policy record](permissions.md). Join `snapshotFingerprint.scopeFingerprint.policyFingerprint` in exactly that order, using one literal period between the 64-character lowercase hex digests. These bind the reviewed selection and transports, the Microsoft scope union and the full policy. The verifier compares them to the signed rebuild. It cannot establish who approved them. Never substitute an installer apply digest or generate approval automatically from the build under test.

```sh
test "$(git rev-parse HEAD)" = "$SHA"
git -c "gpg.ssh.allowedSignersFile=$SIGNERS" verify-commit "$SHA"
node scripts/test/qualification.mjs prepare "$SHA" "$SIGNERS" "$EDITION" "$CFG" "$CFG_SHA256" "$OUT" "$APPROVAL"
node scripts/test/qualification.mjs verify "$SHA" "$SIGNERS" "$EDITION" "$CFG" "$CFG_SHA256" "$OUT" "$APPROVAL"
```

Use strict JSON in `$DIR/private/*.jsonc`. The verifier covers the closed configurations above and at most one reviewed Custom Domain per broker. It does not qualify additional variables, Worker Loaders or environment overrides. Keep programs off on this path. Use the separate [program qualification](programs.md#qualify-a-private-deployment) in an isolated setup. Do not enable extra bindings without equivalent artifact and deployment verification.

The [verifier](../scripts/test/qualification.mjs) rebuilds from the signed Git archive and checks the prepared output. Preserve the reviewed digests and keep output immutable through upload. Deploy with Wrangler using the exact pinned config and checkout. Wrangler rebuilds for upload, so verify the actual provider bytes below. Do not deploy the comparison tree as a substitute for Wrangler’s migration and secret handling. Keep source maps and build notes private. Reject unexpected files, links or module differences. A changed config, including a new custom domain, requires a new review, pin and output. Never reuse an earlier comparison for a different edition.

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

Read the **top-level** Worker `id`. Repeat the get by that ID and require the same name and ID. Verify both subdomain flags are false even if URL fields exist. Inspect account custom domains, zone routes, DNS including wildcards and caller references. Expect no public ingress during bootstrap. After cutover allow only the approved broker Custom Domain. After Ferry is installed the fixture must have exactly that one Worker caller.

Check the current deployment (`.deployments[0]`) and require exactly one version at 100%. Set `VERSION` to its `version_id` for active readback. For preactivation verification use the new upload ID instead. Check the active deployment against the reviewed upload and migration. A version ID differs from the Worker ID.

```sh
cf --profile "$CF_PROFILE" workers versions get "$VERSION" --worker "$WORKER" |
  jq '{id,main_module,compatibility_date,compatibility_flags,exports,bindings:[.bindings[] |
    {name,type,class_name,namespace_id,service,environment,alg,audience}]}'
```

For a staged version compare the pinned version directly with the rebuilt modules before activation, and again after reading the active version from the provider. Set both readback arguments explicitly.

- `PHASE=bootstrap` expects the initial closed installation without the two Worker identity pin secrets. Use `PHASE=pinned` once the broker has both `ENTRA_OIDC_ISSUER` and `ENTRA_OIDC_SUBJECT`, or the fixture has both `BACKEND_OIDC_ISSUER` and `BACKEND_OIDC_SUBJECT`.
- Set `NAMESPACE_SHA256=-` for the backend. For either broker, independently confirm its SQLite namespace in the intended Cloudflare account and record the lowercase SHA-256 of the exact 32-character lowercase hexadecimal namespace ID without a newline. During initial creation keep access closed until this first pin is reviewed. Use the approved pin for updates and recovery. Never learn the expected ID solely from the version being checked.

For the initial deployment, remain closed throughout. Do not write the version response to disk or print it.

```sh
cf --profile "$CF_PROFILE" workers versions get "$VERSION" --worker "$WORKER" --include modules |
  node scripts/test/qualification.mjs verify "$SHA" "$SIGNERS" "$EDITION" "$CFG" "$CFG_SHA256" "$OUT" "$APPROVAL" "$VERSION" "$PHASE" "$NAMESPACE_SHA256"
```

**Automated comparison.** Require the exact version ID, entry, module names, types and bytes, including Microsoft 365’s metered WASM. The verifier also checks the empty version URL list and normalized settings for compatibility date and flags, SQLite exports, class and namespace pin, binding names and types, OIDC algorithms and audiences, and the Ferry service target and environment. It checks returned service properties when present. Secret names and types reveal nothing about the correctness of secret values.

**Manual checks.** Confirm the account and immutable Worker ID own this version. Re-read current traffic and require the reviewed version alone at 100% after activation. Inspect Worker subdomain and preview switches, DNS, domain and zone routing, caller references, observability, Logpush and migration history. Confirm TLS, endpoint metadata and unauthenticated denial after the domain switch. Compare the secret manager’s approved revisions and broker policy with the intended installation. Verify behavior without exporting values. An empty version URL list cannot prove closed ingress. If `props.gateway` is omitted, keep the result unresolved until the authorized live [SF4 checks](security/scope-ferry.md) succeed. Require those runtime checks even when the property is present. Keep the affected path closed on any mismatch.

For each broker follow [Worker OIDC identity lookup](https://developers.cloudflare.com/workers/configuration/federated-credentials/oidc-tokens/). Compare deployment output, when present, with `https://oidc.cloudflare.com/accounts/<account-id>` and `worker:<worker-id>` from the verified account and immutable Worker ID. If output is missing use the documented ID lookup and check the account discovery document and JWKS. Stop on disagreement, suffixes or preview identities. Metadata alone cannot prove a successful exchange.

Add each broker’s verified issuer and subject to **that broker’s** secret-manager item as `ENTRA_OIDC_ISSUER` and `ENTRA_OIDC_SUBJECT`. Use exactly the pair supplied to its Entra federated credential. Keep invitations closed, [publish the pinned version](operations.md#publish-a-reviewed-version) and repeat the binding checks.

1. For Ferry, add `BACKEND_OIDC_ISSUER` and `BACKEND_OIDC_SUBJECT` for **Ferry** to the fixture item. Re-select the fixture config, name and item and [publish its pinned version](operations.md#publish-a-reviewed-version). Recheck isolation.
2. Finalize federation for each broker and require an empty follow-up diff. Keep the policy closed while you [choose the Microsoft consent boundary](setup.md#choose-the-authorization-boundary). Either mode supports a single broker invitation. Restrict the invitation list and local rights independently of the directory grant.
   - **Individual consent** — If Microsoft consent must be limited to the invited member, follow [individual consent](individual-consent.md). Obtain external approval for that member alone. As the same signed-in member, run each applicable read-only check with `--verify-consent --consent individual-read`. Require `verifiedConsent: true` and `consentMode: individual-read` with the exact listed grants. The script never writes consent. If only organization-wide approval is available, stop.
   - **Tenant-wide consent** — Only with explicit organization-wide authorization, follow [tenant approval](setup.md#obtain-tenant-approval-separately). Verify with `--verify-consent --consent tenant` and the registered manifest. Use `--manifest mail-read` for the original M365 registration, `--manifest mail` for fixed full mail, `--manifest catalog` for the active catalog or Ferry, or `--manifest release` only for the explicitly reviewed expanded Microsoft 365 selection. A browser return alone cannot confirm consent.
3. Require [both Entra checks](setup.md#verify-registration-and-grants-before-deployment) for each environment before opening invitations. Require `homeRegistrationVerified: true` from the pinned home `--verify-registration` check and `verifiedConsent: true` from the separate `--verify-consent` check in each consuming tenant. The latter cannot detect changes to the home app or federation. Require a separate review before exposing an origin.

## Decide what can open

Keep invitations empty during bootstrap. A deployer verifies the artifact and bindings. A directory administrator verifies the registration and consent boundary. A service operator checks recovery and monitors the rollout. The backend operator controls private ingress. Document responsibility before opening access. For a [limited installation](operations.md#single-organization-operation), one person can hold several roles. Use authorized test identities only for checks that require enrollment.

| Boundary | Synthetic evidence | Required deployed evidence |
| --- | --- | --- |
| Build and configuration | Signed archive reproduction, offline module and config checks | Compare active provider bytes, version, traffic and bindings. Verify TLS, routing and denial of unintended ingress. |
| Identity and scope | Simulated exchanges, grant reductions, guest and replay denial | Verify the home app, consuming tenant grant, real redemption and renewal, withdrawal and reauthorization for each enabled installation. |
| Scope Ferry | Local verifier and simulated fixture change | Complete [SF4](security/scope-ferry.md#sf4--standalone-only--medium--direct-backend-access-or-excess-authority) with a successful authorized call and live sibling rejection. A simulated write establishes no real backend mutation. |
| Graph and hosts | Mock responses, approval and receipt tests, client simulations | Verify each enabled host and workload against controlled resources, including destination state for permitted changes. Keep untested effects off. |
| Optional programs | Local isolation and budget tests | Require [deployed isolation checks](programs.md#qualify-a-private-deployment) on the intended runtime and enforce the approved budget. |
| Multiple organizations | Synthetic cross-account substitutions | Before expansion prove both tenants independently, simultaneous client routing, cross-tenant denial, refresh and recovery. |

A local pass never substitutes for a required deployed check. Limit access to the scope actually qualified. A missing shared control keeps both brokers closed.

## Bind the broker origin

Use a dedicated [Custom Domain](https://developers.cloudflare.com/workers/configuration/routing/custom-domains/) matching the broker issuer exactly. Keep the fixture private. Record the prior DNS record, proxy state, TTL, TLS configuration and verified rollback destination privately. An existing CNAME blocks attachment. Prepare a maintenance window for DNS and certificate delays. Remove only the reviewed conflicting record at approved cutover. Preserve the former origin and certificate.

Set only the broker's private config `routes` to an array like `[{"pattern":"broker.example.org","custom_domain":true}]` with the real hostname. Re-pin the config, repeat archive verification and check the trigger diff before applying. Even the diff dry run reads live state. The pinned Wrangler labels this command experimental.

```sh
"$W" triggers deploy --config "$CFG" --dry-run --show-diff
"$W" triggers deploy --config "$CFG" --show-diff
```

Repeat version, module and domain readback. Verify authoritative DNS, TLS hostname and chain, domain ownership by the expected Worker and no other ingress. Check both metadata documents over HTTPS without following redirects. Require the exact issuer, resource `<issuer>/mcp` and matching authorization server. An unauthenticated MCP POST must return 401 with a Bearer challenge pointing to the resource document.

```sh
curl -qfsS "$ISSUER/.well-known/oauth-protected-resource/mcp"
curl -qfsS "$ISSUER/.well-known/oauth-authorization-server"
curl -qsS -D - -o /dev/null -X POST "$ISSUER/mcp"
```

Keep the issuer value private and use only a clean client without credentials. On failure [close and roll back](operations.md#close-and-roll-back). For qualification publish a new policy restricted to the verified test member. For individual read access keep only that invitation and allow only `mail.read` or `fixture.read` as applicable. Exercise delegated redemption and refresh, uninvited and guest denial, withdrawal, [client isolation](clients.md) and the applicable [M365](security/m365.md) or [Ferry](security/scope-ferry.md) checks. Keep unverified capabilities closed. Run multi-user scenarios in a separately authorized test installation.
