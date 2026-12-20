import { DurableObject } from "cloudflare:workers";
import { Broker, type BrokerEnv } from "@m365mcp/broker/src/oauth.ts";
import { Keyring } from "@m365mcp/broker/src/state.ts";
import { baseScopes, rights } from "@m365mcp/graph/src/catalog.ts";
import { signInProfile } from "@m365mcp/graph/src/profile.ts";
import { MailReader } from "@m365mcp/graph/src/transport.ts";
import { renderChoices } from "./consent.ts";
import { cursors } from "./cursors.ts";
import { effects } from "./effects.ts";
import { mcp } from "./mcp.ts";

const audience = "https://graph.microsoft.com";

export class M365Broker extends DurableObject<BrokerEnv> {
  readonly #broker: Broker;

  constructor(ctx: DurableObjectState, env: BrokerEnv) {
    super(ctx, env);
    const { sql } = ctx.storage;
    const keys = new Keyring(env, audience);
    const pages = cursors(sql, keys);
    const mail = new MailReader(grant => pages.store(grant, "mail"), sql);
    const changes = effects(sql, keys, mail);
    this.#broker = new Broker(ctx.storage, env, {
      name: "Microsoft 365", audience, rights, baseScopes, renderChoices,
      profile: signInProfile, approval: changes.approval,
      expire(now) {
        pages.expire(now);
        mail.expire(now);
        changes.expire(now);
      },
      nextExpiry() {
        const times = [pages.nextExpiry(), mail.nextExpiry(), changes.nextExpiry()].filter(t => t !== null);
        return times.length ? Math.min(...times) : null;
      },
      invalidate(lineage, retire) {
        mail.invalidate(lineage);
        pages.invalidate(lineage);
        changes.invalidate(lineage, retire);
      },
      handle: (request, grant) => mcp(request, grant, mail, pages.store(grant, "discovery"), changes),
    });
  }

  fetch(request: Request) {
    return this.#broker.fetch(request);
  }

  alarm() {
    return this.#broker.alarm();
  }
}

export default {
  fetch(request, env) {
    return env.BROKER.getByName("authority").fetch(request);
  },
} satisfies ExportedHandler<{ BROKER: DurableObjectNamespace<M365Broker> }>;
