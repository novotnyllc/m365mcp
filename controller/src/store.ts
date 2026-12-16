import { CosmosClient, type Container, type OperationInput } from "@azure/cosmos";
import { ManagedIdentityCredential } from "@azure/identity";

const partition = "analysis";

export interface Change {
  id: string;
  etag?: string;
  value: object;
}
export interface Store {
  read(id: string, signal: AbortSignal): Promise<Change | undefined>;
  commit(changes: Change[], signal: AbortSignal): Promise<boolean>;
}

export function cosmos(endpoint: string, database: string, clientId: string) {
  const client = new CosmosClient({
    endpoint,
    aadCredentials: new ManagedIdentityCredential({ clientId }),
    connectionPolicy: { enableBackgroundEndpointRefreshing: false },
  });
  return adapter(client.database(database).container("leases"));
}

export function adapter(container: Container): Store {
  return {
    async read(id, abortSignal) {
      const { resource, statusCode } = await container.item(id, partition).read({ abortSignal });
      if (statusCode === 404 && !resource) return;
      if (
        statusCode !== 200 ||
        !resource ||
        resource.id !== id ||
        resource.pk !== partition ||
        typeof resource._etag !== "string" ||
        !resource._etag
      )
        throw Error();
      return { id, etag: resource._etag, value: resource };
    },
    async commit(changes, abortSignal) {
      const operations: OperationInput[] = changes.map(({ id, etag, value }) => {
        const resourceBody = { ...value, pk: partition, id };
        return etag
          ? { operationType: "Replace", id, resourceBody, ifMatch: etag }
          : { operationType: "Create", resourceBody };
      });
      const conflict = (code: unknown) => code === 409 || code === 412;
      try {
        const { result, code } = await container.items.batch(operations, partition, { abortSignal });
        if (conflict(code) || result?.some((r) => conflict(r.statusCode))) return false;
        if (
          code !== 200 ||
          result?.length !== changes.length ||
          result.some((r, i) => r.statusCode !== (changes[i]?.etag ? 200 : 201))
        )
          throw Error();
        return true;
      } catch (e) {
        const error = e instanceof Error ? (e.cause ?? e) : e;
        if (conflict((error as { code?: unknown } | null)?.code)) return false;
        // A timeout or malformed response is never evidence we own a run.
        throw Error();
      }
    },
  };
}
