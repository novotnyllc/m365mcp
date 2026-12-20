import { Broker, type BrokerEnv } from "@m365mcp/broker/src/oauth.ts";
import { handle, rights, serverInfo, type BackendBindings } from "./backend.ts";

const graphAppId = "00000003-0000-0000-c000-000000000000";

interface Env extends BrokerEnv, BackendBindings {
  BROKER: DurableObjectNamespace;
  BACKEND_APP_ID: string;
}

export class ScopeFerryAuthority implements DurableObject {
  private readonly broker: Broker;

  constructor(ctx: DurableObjectState, env: Env) {
    if (!/^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/.test(env.BACKEND_APP_ID)
      || env.BACKEND_APP_ID === env.ENTRA_CLIENT_ID || env.BACKEND_APP_ID === graphAppId
      || !env.BACKEND || !env.BACKEND_OIDC) {
      throw Error("Invalid backend configuration");
    }
    this.broker = new Broker(ctx.storage, env, {
      name: serverInfo.title,
      audience: "api://" + env.BACKEND_APP_ID,
      rights,
      handle: (request, grant) => handle(request, grant, env),
    });
  }

  fetch(request: Request) {
    return this.broker.fetch(request);
  }

  alarm() {
    return this.broker.alarm();
  }
}

export default {
  fetch(request, env) {
    return env.BROKER.getByName("authority").fetch(request);
  },
} satisfies ExportedHandler<Env>;
