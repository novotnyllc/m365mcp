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
- `snapshotFingerprint` is the hexadecimal SHA-256 of the compact JSON encoding of the reviewed pins, including transport versions and the selected search contract.

## Review a release selection

The expanded Worker and installer both load [release-pins.ts](../src/release-pins.ts). Adding a contract to the registry leaves it outside that selection. A removed operation or changed revision, limit, dependency, program selection, search contract or transport prevents a mismatched selection from loading. The ordinary mail entry point remains separate.

Run these local commands from the repository root. Use a scratch directory outside the checkout for the candidate and diff.

```sh
node apps/m365/scripts/release-snapshot.mjs --check
node apps/m365/scripts/release-snapshot.mjs --input > "$scratch/candidate.json"
node apps/m365/scripts/release-snapshot.mjs --diff < "$scratch/candidate.json"
node apps/m365/scripts/release-snapshot.mjs --generate < "$scratch/candidate.json" > "$scratch/release-pins.ts"
diff -u apps/m365/src/release-pins.ts "$scratch/release-pins.ts"
```

Set `scratch` to an existing private directory before running the commands. The first round trip should produce no differences on a matching checkout. To propose a different selection, edit the candidate and repeat the last three commands. The generator writes only to standard output. It accepts a strict JSON object with arrays of exact additional operation IDs in `reads`, `changes` and `programReads`, and booleans `removal` and `search`. IDs keep the supplied order. Include all required producers and only explicitly reviewed, separately eligible program reads. There is no wildcard or automatic selection mode. The regular mail choices are built in. A minimal candidate uses empty arrays and both booleans set to false.

`--diff` compares the candidate against the checked-in snapshot, even when an earlier contract can no longer load. The JSON report shows changed rights with their old and new scopes, revisions, limits and transport pins. It also reports changes to Graph scopes, program reads, search, the shared read transport and the authority fingerprint. A null side means the right was added or removed. An empty list means the pins match.

Review the diff against the intended rights, their exact scopes, constraints, transport behavior and localized consequences. The third value in each row is the limits fingerprint. For compiled changes this is also the transport revision. Typed reads have a separate common transport version. The fourth value lists the Graph scopes for that right. The fifth value in a mail row is the read revision or a SHA-256 base64url fingerprint of the exact serialized change transport revision. The authority fingerprint binds the base scopes, ordered rights and prerequisite groups. Search binds the selected operation revision, argument schema and permitted source mappings.

Only after review, replace the tracked pins with the reviewed output, run `--check`, inspect both release-policy formats and verify the release tests. A snapshot does not approve a deployment or change an existing grant. For a same-code rollback, restore the previously approved pin file and run the same checks. Use that file only if it still matches. If a contract has changed, use its matching reviewed build or obtain a new review. Regenerating from old IDs alone would silently accept the new contract.
