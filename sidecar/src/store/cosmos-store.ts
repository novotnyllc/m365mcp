import { CosmosClient, type OperationInput } from "@azure/cosmos";
import { AzureCliCredential, DefaultAzureCredential, ManagedIdentityCredential } from "@azure/identity";
import type { Config } from "../config.ts";
import { active, type Document, type Metadata, type Store, Unavailable } from "./types.ts";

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
      const operations: OperationInput[] = changes.map((change) => {
        if (change.kind === "delete") return { operationType: "Delete", id: change.id };
        const resourceBody = JSON.parse(JSON.stringify(change.doc));
        if (change.kind === "create") return { operationType: "Create", resourceBody };
        if (!change.etag) throw Error();
        return { operationType: "Replace", id: change.id, resourceBody, ifMatch: change.etag };
      });
      const conflict = [404, 409, 412];
      try {
        const result = await container.items.batch(operations, pk);
        if (conflict.includes(result.code ?? 0) || result.result?.some((op) => conflict.includes(op.statusCode)))
          return false;
        if (
          (result.code ?? 500) >= 300 ||
          result.result?.length !== changes.length ||
          result.result.some((op) => op.statusCode >= 300)
        )
          throw new Unavailable();
        return true;
      } catch (error) {
        const cause = error instanceof Error ? (error.cause ?? error) : error;
        if (conflict.includes((cause as { code: number }).code)) return false;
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
