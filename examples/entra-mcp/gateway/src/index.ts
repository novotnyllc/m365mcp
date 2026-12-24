import { Broker, type BrokerEnv } from "@m365mcp/broker/src/oauth.ts";
import { Signals } from "@m365mcp/broker/src/signals.ts";
import { escape, localeFor } from "@m365mcp/broker/src/screen.ts";
import { handle, scopes, serverInfo, type BackendBindings } from "./backend.ts";

const graphAppId = "00000003-0000-0000-c000-000000000000";

const consent = {
  es: {
    read: { label: "Leer el ejemplo", description: "Lee un único ejemplo que siempre devuelve «sample»." },
    write: { label: "Simular una escritura", description: "Envía el valor de prueba «probe» al ejemplo. No se modifica ningún dato." },
  },
  ja: {
    read: { label: "サンプルを読み取る", description: "読み取れるのは「sample」という固定の値だけです。" },
    write: { label: "書き込みをシミュレートする", description: "テスト用の値「probe」を送信します。データは変更されません。" },
  },
};

interface Env extends BrokerEnv, BackendBindings {
  BROKER: DurableObjectNamespace;
  BACKEND_APP_ID: string;
}

export class ExampleAuthority implements DurableObject {
  private readonly broker: Broker;

  constructor(ctx: DurableObjectState, env: Env) {
    if (!/^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/.test(env.BACKEND_APP_ID)
      || env.BACKEND_APP_ID === env.ENTRA_CLIENT_ID || env.BACKEND_APP_ID === graphAppId
      || !env.BACKEND || !env.BACKEND_OIDC) {
      throw Error("Invalid backend configuration");
    }
    const signals = new Signals(ctx.storage);
    this.broker = new Broker(ctx.storage, env, {
      signals,
      name: serverInfo.title,
      audience: "api://" + env.BACKEND_APP_ID,
      // One application and one level. Add a registration for each further level.
      levels: [{ id: "sample", clientId: env.ENTRA_CLIENT_ID, scopes: scopes.map(scope => scope.id) }],
      resolve: chosen => chosen.length === 1 && chosen[0] === "sample" ? { level: "sample", selected: chosen } : undefined,
      renderChoices(levels, { language, details }) {
        const locale = localeFor(language);
        const [read, write] = locale === "en" ? scopes : [consent[locale].read, consent[locale].write];
        const effects = [read, write].map(({ label, description }) => `<li><strong>${label}</strong> ${description}</li>`);
        return levels.map(({ id }, i) => `<label><input type="radio" name="choice" value="${escape(id)}"${i ? "" : " checked"}> ${serverInfo.title}</label>`).join("") +
          "<ul>" + effects.join("") + "</ul>" + details;
      },
      handle: (request, grant) => handle(request, grant, env, signals),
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
