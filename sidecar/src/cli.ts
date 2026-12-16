import { parseArgs } from "node:util";
import { readFileSync } from "node:fs";
import { describeSelection, permissionGroups } from "./permissions.ts";
import { cosmosConfig, guid, tenantId } from "./config.ts";
import { cosmosStore } from "./store/cosmos-store.ts";
import { revokeFamily } from "./store/grants.ts";
import type { Store } from "./store/types.ts";

export async function manage(args: string[], db?: Store) {
  const { values, positionals } = parseArgs({
    args,
    allowPositionals: true,
    options: { tid: { type: "string" }, oid: { type: "string" }, catalog: { type: "string" } },
  });
  const command = positionals[0];
  if (positionals.length !== 1 || (command !== "list-grants" && command !== "revoke-grants")) throw Error();
  const tid = tenantId.parse(values.tid);
  const oid = guid.parse(values.oid);
  if (command === "revoke-grants" && values.catalog !== undefined) throw Error();
  const source = values.catalog ? readFileSync(values.catalog, "utf8") : process.env.PERMISSION_GROUPS;
  const catalog = command === "list-grants" && source ? permissionGroups.parse(JSON.parse(source)) : undefined;
  const store = db ?? cosmosStore(cosmosConfig.parse(process.env), true);
  const grants = await store.list(tid, oid);
  if (command === "revoke-grants") {
    for (const grant of grants) await revokeFamily(store, grant.pk);
    return { revoked: grants.length };
  }
  return grants.map(({ client_id, preset, scopes, created_at, last_used_at }) => ({
    client_id,
    ...describeSelection(preset, catalog),
    scopes,
    created_at,
    last_used_at,
  }));
}
if (import.meta.main) {
  try {
    console.log(JSON.stringify(await manage(process.argv.slice(2)), null, 2));
  } catch {
    console.error(
      "Grant management failed. Check Azure CLI access, COSMOS_ENDPOINT, COSMOS_DATABASE, and list-grants or revoke-grants --tid <guid> --oid <guid>.",
    );
    process.exitCode = 1;
  }
}
