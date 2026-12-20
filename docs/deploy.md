# Deploy M365 MCP and Scope Ferry

Deploy either broker independently. M365 calls Microsoft Graph. Scope Ferry calls a private Worker. Its sample backend simulates two operations. For another backend, start with [adaptation](scope-ferry.md#adapt-another-mcp-backend).

## Prepare a closed installation

Use a clean, reviewed checkout on Node 26.15.0, Bash with pipefail, jq, Cloudflare CLI 1.2 and the locked Wrangler. The secret example uses the standard Unix password store (`pass`). Run from the repository root. Use a private terminal without recording, tracing, debug logging, inherited credentials or project dotenv files. Keep the installation inventory and approval records outside source control.

```sh
set -eo pipefail
set +x
set +o history
unset NODE_OPTIONS NODE_DEBUG BASH_ENV
umask 077
export WRANGLER_SEND_METRICS=false WRANGLER_WRITE_LOGS=false WRANGLER_LOG_SANITIZE=true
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
PROGRAM_ARGS=()
```

Use strict JSON in `$DIR/private/*.jsonc` and at most one reviewed Custom Domain per broker. Leave the array empty for bootstrap, ordinary deployments and mail recovery. No environment overrides are allowed.

### Optional expanded JavaScript profile

Enable this profile only for `EDITION=expanded` on an already pinned broker. Require separate approval for [deployed program isolation](programs.md#qualify-a-private-deployment) and [cost](operations.md#cost-and-capacity). Keep the private installation restricted to one organization and one invited member. Follow the [manual monitoring schedule](operations.md#single-organization-operation) without external on-call coverage. Do not infer program authorization from Graph consent.

Use the approved `PROGRAM_SEAL` (metered WASM digest, period, guest source digest) and independently compare it with [the signed build](../apps/m365/src/program-version.ts). Set `MONTHLY_LIMIT` to the reviewed UTC allowance for this authority, a decimal string from `1` to `1000` without padding. Include failed launches and the combined cost of all authorities in the review. Starting with the expanded config, add exactly one `worker_loaders` entry for `LOADER` and the two plain string variables from the [program example](programs.md#qualify-a-private-deployment). Require `vars.PROGRAMS_VERIFIED` to match the seal and `vars.PROGRAMS_MONTHLY_LIMIT` to match the allowance. Keep these values out of the secret pipe. Review and pin this new config and use a fresh output directory.

```sh
PROGRAM_ARGS=(--programs "$PROGRAM_SEAL" "$MONTHLY_LIMIT")
```

### Prepare and verify

Use the same argument array on every call for the selected configuration. Run from a clean checkout. Reject an untrusted signer, any tracked drift, a digest mismatch or a changed budget.

```sh
test "$(git rev-parse HEAD)" = "$SHA"
git -c "gpg.ssh.allowedSignersFile=$SIGNERS" verify-commit "$SHA"
node scripts/test/qualification.mjs prepare "$SHA" "$SIGNERS" "$EDITION" "$CFG" "$CFG_SHA256" "$OUT" "$APPROVAL" "${PROGRAM_ARGS[@]}"
node scripts/test/qualification.mjs verify "$SHA" "$SIGNERS" "$EDITION" "$CFG" "$CFG_SHA256" "$OUT" "$APPROVAL" "${PROGRAM_ARGS[@]}"
```

The [verifier](../scripts/test/qualification.mjs) rebuilds from the signed Git archive and checks the prepared output. Preserve the reviewed digests and keep output immutable through upload. Deploy with Wrangler using the exact pinned config and checkout. Wrangler rebuilds for upload, so verify the actual provider bytes below. Do not deploy the comparison tree as a substitute for Wrangler’s migration and secret handling. Keep source maps and build notes private. Reject unexpected files, links or module differences. A changed config, including a new custom domain, requires a new review, pin and output. Never reuse an earlier comparison for a different edition.

## Supply bindings once per version

Prepare one encrypted secret-manager item per Worker. Store one JSON object of string values. Encode nested JSON as strings. Review names and contents in the secure store. Never put values in arguments, environment variables, files in the checkout or console output.

- Each broker needs `ISSUER` (canonical HTTPS origin), `ENTRA_CLIENT_ID`, `BROKER_KEYS` and `BROKER_POLICY`. Use [the key and policy formats](setup.md#configure-and-qualify-access). Start with policy `{"version":"closed","tenants":{}}`. Omit both `ENTRA_OIDC_ISSUER` and `ENTRA_OIDC_SUBJECT` only during initial identity discovery. A broker without both pins blocks sign-in and renewal and cannot start with invitations. Ferry also needs `BACKEND_APP_ID`.
- The fixture needs `TENANT_ID`, `INVITED_OID`, `BROKER_APP_ID` (Ferry client ID) and `BACKEND_APP_ID` (API ID). Initially omit both identity pins so authorization fails closed.
- Never supply an Entra client secret, user token or Worker assertion. The broker obtains short-lived assertions from the native binding.

### Stage the exact secret map

Use a private, unrecorded shell with the settings above. Set `ITEM` to a **nonsecret selector** in the standard `pass` store. Review and lock that item revision, the checkout and the config against concurrent edits through upload. Keep the explicit policy in the encrypted item, including each tenant’s actual rights list. Do not store the packed result there or put secret values in commands, temporary files, traces or CI logs.

Choose the binding phase and representation together.

| Target | PHASE | FORMAT |
| --- | --- | --- |
| First deployment, no identity pins, empty broker tenants | `bootstrap` | `plain` |
| Pinned mail, Scope Ferry or private fixture | `pinned` | `plain` |
| Pinned expanded M365 with a small policy | `pinned` | `plain` |
| Pinned expanded M365 with a large explicit rights list | `pinned` | `packed` |

Run the following read-only check for the initial closed deployment. Pinned checks and uploads also require the independently verified digest of the OIDC source Worker ID as the last argument. The helper checks the subject against that digest. Upload also checks the OIDC account and any configured broker Custom Domain against the issuer. Require `Verified.` **and** a successful pipeline with `pipefail`. Never run the secret producer alone. For updates use the corresponding [publication steps](operations.md#publish-a-reviewed-version).

```sh
PHASE=bootstrap
FORMAT=plain
env -i HOME="$HOME" PATH="$PATH" pass show "$ITEM" 2>/dev/null |
  node scripts/worker-secrets.mjs verify "$EDITION" "$PHASE" "$FORMAT"
```

The [staging helper](../scripts/worker-secrets.mjs) checks one JSON map, exact secret names for the edition and phase, nonempty string values and the final UTF-8 byte count of each secret. It limits the input JSON to 1 MiB and requires each staged value to be **under 5,000 bytes**. It minifies the explicit policy. In packed mode it uses the [expanded build’s codec](../apps/m365/src/deployed-policy.ts) and compares the decoded policy with the original, including every right ID regardless of order. The result is still one `BROKER_POLICY` string. There is no split, truncation or automatic format switch. If it cannot fit, stop and review a narrower policy. Never drop a reviewed scope, key or invitation just to pass the size check.

To test a policy separately, feed just the explicit policy JSON from a trusted private pipe into `node apps/m365/scripts/deployed-policy.mjs pack`. Pipe its output directly into `node apps/m365/scripts/deployed-policy.mjs verify` without a newline or intermediate file. The packed string is sensitive. The whole-map helper above handles this conversion for deployment.

### First closed deployment

After reviewing the target, run once per new Worker in the order above. Use the approved config path and digest from signed qualification. The command waits for `pass` to complete successfully, repeats staging in memory and hands a single JSON object to the locked Wrangler through `--secrets-file /dev/stdin`. It prints only the returned version ID on success. Keep that ID private.

```sh
node scripts/worker-secrets.mjs deploy "$EDITION" bootstrap plain "$CFG" "$CFG_SHA256" "$ITEM"
```

[Wrangler secrets](https://developers.cloudflare.com/workers/configuration/secrets/) are additive. Omission cannot remove an old binding. On failure or an ambiguous result, stop and inspect remote state before considering another submission. A failed command can leave a deployed version. Check the secret-manager revision separately because version metadata cannot attest to policy contents.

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

For a staged version compare the pinned version directly with the rebuilt modules before activation, and again after reading the active version from the provider. Set the readback arguments explicitly.

- `PHASE=bootstrap` expects the initial closed installation without the two Worker identity pin secrets. Use `PHASE=pinned` once the broker has both `ENTRA_OIDC_ISSUER` and `ENTRA_OIDC_SUBJECT`, or the fixture has both `BACKEND_OIDC_ISSUER` and `BACKEND_OIDC_SUBJECT`.
- Set `NAMESPACE_SHA256=-` for the backend. For either broker, independently confirm its SQLite namespace in the intended Cloudflare account and record the lowercase SHA-256 of the exact 32-character lowercase hexadecimal namespace ID without a newline. During initial creation keep access closed until this first pin is reviewed. Use the approved pin for updates and recovery. Never learn the expected ID solely from the version being checked.

For activation, independently verify the immutable Worker ID in the intended account. Set `WORKER_ID_SHA256` to the approved lowercase SHA-256 of the exact ID bytes without a newline. This is a separate pin from the SQLite namespace. Use the raw CLI responses directly. Never print the combined response, save it to disk or filter fields through a JSON processor.

```sh
CHECK_ARGS=()
if [[ "$PHASE" == pinned ]]; then
  CHECK_ARGS=(--activation "${WORKER_ID_SHA256:?Missing Worker ID pin}")
fi
provider_readback() {
  if [[ "$PHASE" == pinned ]]; then
    printf '%s' '{"worker":'
    cf --profile "$CF_PROFILE" workers get "$WORKER" || return 1
    printf '%s' ',"version":'
  fi
  cf --profile "$CF_PROFILE" workers versions get "$VERSION" --worker "$WORKER" --include modules || return 1
  if [[ "$PHASE" == pinned ]]; then printf '%s' '}'; fi
}
provider_readback |
  node scripts/test/qualification.mjs verify "$SHA" "$SIGNERS" "$EDITION" "$CFG" "$CFG_SHA256" "$OUT" "$APPROVAL" "$VERSION" "$PHASE" "$NAMESPACE_SHA256" \
    "${PROGRAM_ARGS[@]}" "${CHECK_ARGS[@]}"
```

**Activation gate.** A bootstrap check permits closed identity discovery only. Require a successful verification with `PHASE=pinned`, `--activation "$WORKER_ID_SHA256"` last and `purpose: activation` for the exact version before admitting traffic. Repeat against the version serving 100%. Preserve the verifier output privately alongside the reviewed commit, edition and configuration pin. Neither the prepared artifact nor a `bootstrap` or `pinned-readback` result qualifies. Compare `readback.workerIdSHA256` with the Worker pin. For programs also match `programs.seal` and `programs.monthlyLimit` to the approved values. A receipt cannot prove actual isolation or enforce an account budget. Stop on missing evidence and [suspend programs](operations.md#suspend-programs) on drift.

**Automated comparison.** Require the exact version ID, entry, module names, types and bytes, including Microsoft 365’s metered WASM. The verifier also checks the empty version URL list and normalized settings for compatibility date and flags, SQLite exports, class and namespace pin, binding names and types, OIDC algorithms and audiences, and the Ferry service target and environment. For the program profile it requires the Worker Loader and exact plain-text seal and limit. It checks returned service properties when present. Activation compares the pinned Worker ID, name and domain list. It requires Standard usage, matching environment bindings, disabled workers.dev and previews, disabled logs and traces with no destinations, no Logpush, tail consumers, queues, dispatch outbounds or placement override. A broker must reference its own pinned SQLite namespace and have no Worker callers. The fixture can have zero or one caller during setup. The count cannot establish the caller’s identity. Reject unrecognized Worker or version settings and repeat qualification after review. Secret names and types reveal nothing about the correctness of secret values.

**Manual checks.** Complete these even after a successful version comparison.

- Confirm the account and immutable Worker ID own this version. Re-read current traffic and require the reviewed version alone at 100% after activation.
- Review effective Worker settings independently, including on fallback. Require only approved caller references and no tail consumers, placement overrides, schedules, extra event triggers or telemetry destinations. Check every effective trigger against the approved inventory. Verify observability, invocation logging, Logpush, previews and workers.dev are off. Inspect DNS, Custom Domains, zone routes and migration history. Treat missing evidence and unknown metadata as unresolved until independently reviewed. Never discard fields from provider output to make verification pass.
- Confirm TLS, endpoint metadata and unauthenticated denial after the domain switch. Compare the secret manager’s approved revisions and broker policy with the intended installation. Verify behavior without exporting values. An empty version URL list cannot prove closed ingress.
- Verify that the fixture’s sole caller after setup is the intended Ferry Worker. If `readback.gatewayProps` is `unreported`, keep the result unresolved until the authorized live [SF4 checks](security/scope-ferry.md) succeed. Require those runtime checks even when the property is present. Keep the affected path closed on any mismatch.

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

Keep invitations closed during the switch. Repeat pinned activation verification against the new domain configuration, then check effective routing. Verify authoritative DNS, TLS hostname and chain, domain ownership by the expected Worker and no other ingress. Check both metadata documents over HTTPS without following redirects. Require the exact issuer, resource `<issuer>/mcp` and matching authorization server. An unauthenticated MCP POST must return 401 with a Bearer challenge pointing to the resource document.

```sh
curl -qfsS "$ISSUER/.well-known/oauth-protected-resource/mcp"
curl -qfsS "$ISSUER/.well-known/oauth-authorization-server"
curl -qsS -D - -o /dev/null -X POST "$ISSUER/mcp"
```

Keep the issuer value private and use only a clean client without credentials. On failure [close and roll back](operations.md#close-and-roll-back). For qualification publish a new policy restricted to the verified test member. For individual read access keep only that invitation and allow only `mail.read` or `fixture.read` as applicable. Exercise delegated redemption and refresh, uninvited and guest denial, withdrawal, [client isolation](clients.md) and the applicable [M365](security/m365.md) or [Ferry](security/scope-ferry.md) checks. Keep unverified capabilities closed. Run multi-user scenarios in a separately authorized test installation.
