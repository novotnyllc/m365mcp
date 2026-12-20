# Private Workflow caller

This is an optional disposable caller for the [closed probe](../README.md). Its only service binding is `TARGET`. It exports `ProbeCaller` without an HTTP handler, self-binding, public route, preview, schedule or event subscription.

## Local verification

Use the locked dependencies from the repository root. Miniflare supplies a test-only Workflow start handle and a synthetic in-memory secret.

```sh
node --test scripts/fixtures/program-probe/caller/index.test.mjs
node_modules/.bin/wrangler deploy --dry-run --name closed-caller-check --config scripts/fixtures/program-probe/caller/wrangler.example.jsonc --outdir "$PWD/dist/caller"
```

## Authorized synthetic run

1. Verify the provider profile, account, disposable names and permission to create and remove both Workers and the Workflow. Limit Workflow starts to the authorized operator. Do not bind any other caller to the Workflow. Provider state retains instance inputs and step results even with Worker logs off.
2. Follow the probe setup with `PROBE_ORIGIN` set to `https://fixture.invalid` and the independently approved staging `PROBE_METADATA_ORIGIN` configured on the probe only. Generate one random 32-byte capability as 64 lowercase hex characters. Supply it to the caller's native `SINGLE_USE` secret. Supply only the lowercase hex SHA-256 digest of that ASCII string to the probe's `PROBE_SHA256`. Use secure secret inputs. Keep both values out of commands, files and Workflow parameters.
3. In an ignored private copy of [the template](wrangler.example.jsonc), point `main` to this caller's `index.ts`. Set a unique Worker name, a unique `exports.ProbeCaller.name` and the exact verified probe Worker name in `services[0].service`. Deploy the isolated configurations only under authorization. Verify the effective target binding, secret names, Workflow ownership and absence of ingress before starting.
4. With the verified account selected, use the provider-authenticated CLI. Set `PROFILE` and `WORKFLOW` to the verified profile and disposable Workflow name. Check identity first, then start exactly once with the fixed ID and **no parameters or body**.

```sh
cf --profile "$PROFILE" workflows get "$WORKFLOW"
cf --profile "$PROFILE" workflows instances create "$WORKFLOW" --instance-id program-probe-once
```

Check the same instance until terminal. Never restart it or resend the POST. The step has zero retries and a 45-second timeout. It sends one empty POST through the service binding, with a 34-second request timeout and up to ten seconds to read 512 bytes.

```sh
cf --profile "$PROFILE" workflows instances get program-probe-once --workflow-name "$WORKFLOW" |
  jq '(.result // .) | {status, output}'
```

Keep only the final synthetic report. Require completion, output `status` 200 and the [probe's exact boolean criteria](../README.md#limits-and-interpretation). Status 0 covers invalid input, transport failures and malformed reports. A 404, 409 or 503 carries no response body. Missing or incomplete evidence leaves programs disabled.

After confirming the exact disposable identities and cleanup authorization, delete the terminal instance and Workflow. Remove the caller Worker and secret separately, then complete the probe cleanup. Verify all resources are gone. Never reuse the fixed ID to repeat a run.

```sh
cf --profile "$PROFILE" workflows instances delete program-probe-once --workflow-name "$WORKFLOW"
cf --profile "$PROFILE" workflows delete "$WORKFLOW"
```
