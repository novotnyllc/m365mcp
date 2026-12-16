import { ManagedIdentityCredential, type AccessToken, type TokenCredential } from "@azure/identity";
import type { Config } from "../config.ts";
import { Unavailable } from "../store/types.ts";

export function clientAuth(config: Config, credential?: TokenCredential): () => Promise<Record<string, string>> {
  if (config.ENTRA_CLIENT_SECRET) return async () => ({ client_secret: config.ENTRA_CLIENT_SECRET! });
  const identity = credential ?? new ManagedIdentityCredential({ clientId: config.UAMI_CLIENT_ID });
  let cached: AccessToken | null = null;
  return async () => {
    if (!cached || cached.expiresOnTimestamp < Date.now() + 60000) {
      cached = await identity.getToken("api://AzureADTokenExchange/.default");
    }
    if (!cached || cached.expiresOnTimestamp <= Date.now()) throw new Unavailable();
    return {
      client_assertion: cached.token,
      client_assertion_type: "urn:ietf:params:oauth:client-assertion-type:jwt-bearer",
    };
  };
}
