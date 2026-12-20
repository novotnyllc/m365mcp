# Inspect the release policy

From the repository root with Node 26 and the locked dependencies installed, run either command on a reviewed checkout.

```sh
node apps/m365/scripts/release-policy.mjs --markdown
node apps/m365/scripts/release-policy.mjs --json
```

The first command prints a public Markdown summary. The second prints the complete JSON inventory and is the default. Both write only to standard output. No login, account identifiers, policy file or network connection are required. Repeating a command on the same checkout and dependency versions produces identical bytes.

The inventory describes the expanded [release selection](../src/release-selection.ts). The default Worker still uses its own mail catalog. The inventory cannot establish deployment status, tenant consent or any user's permissions. Keep invitations closed until qualification. Never copy the entire inventory into a tenant policy.

- `rights` lists compiled choices and their scope and revision requirements. Each group in `requiresAny` needs one selected producer. Every entry in `requiresRights` needs its own selection. `requiresEligible` controls whether a choice can appear.
- `programs` lists optional JavaScript permissions and their supported reads. The runtime must be qualified and enabled. Each read and its prerequisites still need ordinary permission. The original `mail.programs` choice can remain selected while `mail.read` is off, but cannot run until that read is selected again.
- `delegatedScopes` is the Graph scope union, including `baseScopes`. Adding `identityScopes` gives `scopeUnion`. Compare `scopeFingerprint` with the [installer](../../../scripts/setup-entra.ts) result for `--manifest release`. The fingerprint covers sorted scope names, independent of tenant and application IDs.
- `limitsFingerprint` is the compiled SHA-256 digest in unpadded base64url. For older mail actions it hashes the JSON limits schema. A null value means the right has no separate limits field.
- `policyFingerprint` covers the inventory without that field. Both top-level fingerprints are hexadecimal SHA-256 over compact UTF-8 JSON in emitted order with no trailing newline. They support comparison only. Verify the signed source separately.
