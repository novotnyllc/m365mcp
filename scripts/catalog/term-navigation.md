# Term store navigation evidence

Run the offline catalog with the locked v1.0 and beta OpenAPI inputs and docs archive. Supply the same metadata directory, including both pinned CSDL files, to the second command.

```sh
node scripts/catalog.ts "$dir/v1.0.yaml" "$dir/beta.yaml" "$dir/docs.tar.gz" --resolutions > "$out/resolutions.json"
node scripts/catalog/term-navigation.ts "$dir" "$out/resolutions.json" > "$out/term-tasks.jsonl"
```

The second command reports only pending GET selectors. Each task record preserves the requested URL template, intermediate wire comparisons, required rights, projected fields, reference bindings and paging mode. It cannot select a transport. A record with a task is conditional on making the stated protected selections. No supplied ID, URL or raw group name substitutes for an issued site, set or term reference.

## Pinned Microsoft evidence

- The [metadata revision](https://github.com/microsoftgraph/msgraph-metadata/tree/3b4f454d217534ce29fe01d4132dd17a3ce3f415) supplies both OpenAPI descriptions and CSDL models. [navigation.ts](navigation.ts) checks their hashes, typed navigation declarations, response schemas, keys, query parameters, lifecycle, security declarations and paging. Shared response shapes alone confer no permission.
- The [v1.0 set definition](https://github.com/microsoftgraph/microsoft-graph-docs-contrib/blob/bb9ba2fd2eb76d168b667f522aeda0d3c22fadc1/api-reference/v1.0/resources/termstore-set.md) distinguishes first-level children from all terms and identifies the parent group. The [v1.0 children method](https://github.com/microsoftgraph/microsoft-graph-docs-contrib/blob/bb9ba2fd2eb76d168b667f522aeda0d3c22fadc1/api-reference/v1.0/api/termstore-term-list-children.md) supports the two site selectors. A checked set retains its group issuer. Each descendant requires a term issued under the same site and set. The three separate child permissions leave the existing summaries unchanged.
- The [beta group definition](https://github.com/microsoftgraph/microsoft-graph-docs-contrib/blob/bb9ba2fd2eb76d168b667f522aeda0d3c22fadc1/api-reference/beta/resources/termstore-group.md) distinguishes global, site collection and system groups. The [beta list method](https://github.com/microsoftgraph/microsoft-graph-docs-contrib/blob/bb9ba2fd2eb76d168b667f522aeda0d3c22fadc1/api-reference/beta/api/termstore-list-groups.md) and its OpenAPI filter parameter support a constrained lookup. The held reader requires an exact display name, checks that name again on receipt and accepts only global groups. It has no fallback to an unfiltered request. [The general-store proof](areas/sharepoint-general.proofs.ts) checks each request template, delegated page scope and model separately. Exact filter support has only been tested offline.
- [Terms](https://github.com/microsoftgraph/microsoft-graph-docs-contrib/blob/bb9ba2fd2eb76d168b667f522aeda0d3c22fadc1/api-reference/v1.0/resources/termstore-term.md) can belong to a different creation set. [Pin and reuse links](https://github.com/microsoftgraph/microsoft-graph-docs-contrib/blob/bb9ba2fd2eb76d168b667f522aeda0d3c22fadc1/api-reference/v1.0/resources/termstore-relation.md) can cross sets. A child listing proves a selected edge at listing time. It cannot establish the creation set or authorize following either endpoint of a relation.

## Scope of the replay

The reviewed input contained 1,358 pending rows. Eleven documented beta GETs gained held contracts. The remaining 1,347 rows include 301 changes and 1,046 GETs. All 1,046 GET URLs remain pending. The report found a conditional way to perform 34 site tasks and 34 general-store tasks using only separately documented canonical reads. Of those 68, 42 use reciprocal grouping, 22 use a protected selection without reciprocal grouping and four use a separately checked parent group.

The other 978 GETs retain an explicit reason. In order of classification, 215 are count routes, six are path-based sites, 365 require a Microsoft 365 group and site, 122 specify a distinct store, 117 lack a complete same-version site chain, 120 require relation identities or endpoints, 24 refer to a term’s creation set and nine select different collections. None gain a delegated scope or an exclusion from this report.
