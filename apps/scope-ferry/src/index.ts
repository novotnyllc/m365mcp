import { Broker, type BrokerEnv } from "@m365mcp/broker/src/oauth.ts";
import { Signals } from "@m365mcp/broker/src/signals.ts";
import { localeFor } from "@m365mcp/broker/src/messages.ts";
import { handle, rights, serverInfo, type BackendBindings } from "./backend.ts";

const graphAppId = "00000003-0000-0000-c000-000000000000";

const consent = {
  en: {
    start: "Sign in with your work or school account to try this demo with sample data.",
  },
  es: {
    start: "Inicia sesión con tu cuenta profesional o educativa para probar esta demostración con datos de ejemplo.",
    read: { label: "Leer el ejemplo", description: "Lee un único ejemplo que siempre devuelve «sample»." },
    write: { label: "Simular una escritura", description: "Envía el valor de prueba «probe» al ejemplo. No se modifica ningún dato." },
  },
  ja: {
    start: "職場または学校のアカウントでサインインして、サンプルデータを使ったデモをお試しください。",
    read: { label: "サンプルを読み取る", description: "読み取れるのは「sample」という固定の値だけです。" },
    write: { label: "書き込みをシミュレートする", description: "テスト用の値「probe」を送信します。データは変更されません。" },
  },
};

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
    const signals = new Signals(ctx.storage);
    this.broker = new Broker(ctx.storage, env, {
      signals,
      name: serverInfo.title,
      startSummary: language => consent[localeFor(language)].start,
      describeChoice(right, language) {
        const locale = localeFor(language);
        if (locale === "en") return right;
        const text = consent[locale];
        if (right.id === "fixture.read") return text.read;
        if (right.id === "fixture.write") return text.write;
        return right;
      },
      audience: "api://" + env.BACKEND_APP_ID,
      rights,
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
