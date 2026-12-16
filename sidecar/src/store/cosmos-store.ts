import { CosmosClient, type OperationInput } from "@azure/cosmos";
import { AzureCliCredential, DefaultAzureCredential, ManagedIdentityCredential } from "@azure/identity";
import type { Config } from "../config.ts";
import { active, type Change, type Document, type Metadata, type Store, Unavailable } from "./types.ts";

export function cosmosStore(
  c: Pick<Config, "COSMOS_ENDPOINT" | "COSMOS_DATABASE" | "UAMI_CLIENT_ID">,
  cli = false,
): Store {
  const aadCredentials = cli
    ? new AzureCliCredential()
    : c.UAMI_CLIENT_ID
      ? new ManagedIdentityCredential({ clientId: c.UAMI_CLIENT_ID })
      : new DefaultAzureCredential();
  const client = new CosmosClient({
    endpoint: c.COSMOS_ENDPOINT,
    aadCredentials,
    connectionPolicy: { enableBackgroundEndpointRefreshing: false },
  });
  const container = client.database(c.COSMOS_DATABASE).container("auth_state");
  return {
    async read(pk, id) {
      const { resource } = await container.item(id, pk).read<Document>();
      if (resource && (resource.id !== id || resource.pk !== pk)) throw Error();
      return resource;
    },
    async batch(pk, changes) {
      if (!changes.length || changes.length > 100) throw new Unavailable();
      const operations: OperationInput[] = changes.map((change) => {
        if (change.kind === "delete") return { operationType: "Delete", id: change.id };
        if (change.doc.pk !== pk || change.doc.id !== change.id) throw new Unavailable();
        const resourceBody = JSON.parse(JSON.stringify(change.doc));
        if (change.kind === "create") return { operationType: "Create", resourceBody };
        if (!change.etag) throw Error();
        return { operationType: "Replace", id: change.id, resourceBody, ifMatch: change.etag };
      });
      // A missing Create target means missing infrastructure, never a stale item.
      const conflicts = (code: number | undefined, change?: Change) =>
        code === 409 || code === 412 || (code === 404 && change !== undefined && change.kind !== "create");
      const success = (code: number | undefined) => code !== undefined && Number.isInteger(code) && code >= 200 && code < 300;
      try {
        const result = await container.items.batch(operations, pk);
        if (
          conflicts(result.code) ||
          result.result?.some((op, i) => conflicts(op.statusCode, changes[i]))
        )
          return false;
        if (
          !success(result.code) ||
          result.result?.length !== changes.length ||
          result.result.some((op) => !success(op.statusCode))
        )
          throw new Unavailable();
        return true;
      } catch (error) {
        const cause = error instanceof Error ? (error.cause ?? error) : error;
        const code = (cause as { code?: number } | null)?.code;
        if (conflicts(code)) return false;
        if (code === 404) throw new Unavailable();
        throw error;
      }
    },
    async children(pk) {
      return (
        await container.items
          .query<string>("SELECT VALUE c.id FROM c WHERE c.id != 'grant'", { partitionKey: pk })
          .fetchAll()
      ).resources;
    },
    async list(tid, oid) {
      const { resources } = await container.items
        .query<Metadata>({
          query:
            "SELECT c.id,c.pk,c.type,c.status,c.tid,c.oid,c.client_id,c.preset,c.scopes,c.created_at,c.last_used_at,c.idle_expiry,c.absolute_expiry FROM c WHERE c.type = 'grant' AND c.tid=@tid AND c.oid=@oid",
          parameters: [
            { name: "@tid", value: tid },
            { name: "@oid", value: oid },
          ],
        })
        .fetchAll();
      return resources.filter(active);
    },
  };
}
