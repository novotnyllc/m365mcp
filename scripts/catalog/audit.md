# Catalog evidence replay

CI runs `node scripts/catalog/audit.ts --download`. This checks the locked inventory, documentation, CSDL models, reviewed contracts and resolution accounting. The compact result describes the supplied-drive Excel actions. Pending capabilities are allowed in this replay. The separate `--coverage` gate rejects any pending source.

For offline use, supply a directory containing `v1.0.yaml`, `beta.yaml`, `v1.0-Prod.csdl`, `beta-Prod.csdl` and `docs.tar.gz`.

```sh
node scripts/catalog/audit.ts --offline "$dir"
node scripts/catalog.ts "$dir/v1.0.yaml" "$dir/beta.yaml" "$dir/docs.tar.gz" --resolutions > "$out/resolutions.json"
node scripts/catalog.ts "$dir/v1.0.yaml" "$dir/beta.yaml" "$dir/docs.tar.gz" --coverage
```

The detailed catalog modes find each CSDL beside its YAML. The [metadata commit](https://github.com/microsoftgraph/msgraph-metadata/tree/3b4f454d217534ce29fe01d4132dd17a3ce3f415) supplies `openapi/{version}/openapi.yaml` and `schemas/{version}-Prod.csdl`. The [source lock](../../packages/graph/openapi.lock) pins the docs archive and YAML. [Calculator provenance](provenance-drive-calculators.ts) pins the CSDL files. To fetch missing public files only, run `node scripts/catalog/audit.ts --download "$dir"`. The runner checks every cached or downloaded file before extraction, rejects invalid cached bytes and removes temporary files after replay. It leaves the input directory unchanged.

## Workbook scope and version choice

The proof follows the user's owned business drive and item references. It checks the workbook relationship, bound POST action, ordered JSON keys, result, current item metadata and nonpersistent session lifecycle. The Excel resource grants Files.ReadWrite for this use, and each version has its own delegated helper permissions and supplied-drive session SDK examples. The v1.0 VLOOKUP example corroborates its selector. No individual function permission table is assumed. The model's JSON values have no scalar type guarantee, so the local compiler limits both arguments and results to the reviewed scalar contracts.

The 231 matched beta actions provide the same result fields and require the same calls. Each is an alternate for a v1.0 evidence selection. The comparison grants no fallback, runtime access or release selection. DAYS360 and 134 other signatures in each version stay pending. Grouping Excel DELTA with drive change feeds in OpenAPI confers no alias.
