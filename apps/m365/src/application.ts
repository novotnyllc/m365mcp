import { Broker, type BrokerEnv } from "@m365mcp/broker/src/oauth.ts";
import { choiceAssets, renderChoices, subtitle } from "./consent.ts";
import { scopes } from "./scopes.ts";
import type { Programs } from "./loader.ts";
import { mcp, serverInfo } from "./mcp.ts";

export type Env = BrokerEnv;

export function createApplication(storage: DurableObjectStorage, env: Env, programs?: Programs) {
  return new Broker(storage, env, {
    name: serverInfo.title, subtitle,
    audience: "https://graph.microsoft.com", scopes,
    renderChoices, choiceAssets,
    handle: (request, grant) => mcp(request, grant, programs),
  });
}
