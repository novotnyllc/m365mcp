import { Broker, type BrokerEnv } from "@m365mcp/broker/src/oauth.ts";
import { levelScopes, type LevelName } from "@m365mcp/graph/src/scopes.ts";
import { graphDownload } from "@m365mcp/graph/src/transport.ts";
import { connection } from "./connection.ts";
import { choiceAssets, renderChoices, resolve, subtitle } from "./consent.ts";
import type { Programs } from "./loader.ts";
import { mcp } from "./mcp.ts";

// ENTRA_CLIENT_ID stays the Elevated application, because stored records are encrypted under it.
export type Env = BrokerEnv & { ENTRA_READ_CLIENT_ID: string; ENTRA_STANDARD_CLIENT_ID: string };

export function createApplication(storage: DurableObjectStorage, env: Env, programs?: Programs) {
  const level = (id: LevelName, clientId: string) => ({ id, clientId, scopes: levelScopes[id] });
  return new Broker(storage, env, {
    name: "Connector for M365", subtitle,
    audience: "https://graph.microsoft.com", invitationOnly: true,
    levels: [level("read-only", env.ENTRA_READ_CLIENT_ID), level("standard", env.ENTRA_STANDARD_CLIENT_ID),
      level("elevated", env.ENTRA_CLIENT_ID)],
    resolve, renderChoices, choiceAssets,
    handle: (request, grant, report) => mcp(request, connection(grant), programs, report),
    download: (target, grant, signal) => {
      const { request, size } = target as { request: unknown; size?: number };
      return graphDownload(connection(grant), request, size, signal);
    },
  });
}
