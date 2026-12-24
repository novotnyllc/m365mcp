import { Broker, type BrokerEnv } from "@m365mcp/broker/src/oauth.ts";
import { choiceAssets, renderChoices, subtitle } from "./consent.ts";
import { scopes } from "./scopes.ts";
import type { Programs } from "./loader.ts";
import { mcp } from "./mcp.ts";
import { graphDownload } from "@m365mcp/graph/src/transport.ts";

export type Env = BrokerEnv;

export function createApplication(storage: DurableObjectStorage, env: Env, programs?: Programs) {
  return new Broker(storage, env, {
    name: "Connector for M365", subtitle,
    audience: "https://graph.microsoft.com", scopes,
    renderChoices, choiceAssets,
    handle: (request, grant) => mcp(request, grant, programs),
    download: (target, grant, signal) => {
      const { request, size } = target as { request: unknown; size?: number };
      return graphDownload(grant, request, size, signal);
    },
  });
}
