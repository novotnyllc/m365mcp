import { DurableObject } from "cloudflare:workers";
import { Broker, type BrokerEnv } from "@m365mcp/broker/src/oauth.ts";
import { Signals } from "@m365mcp/broker/src/signals.ts";
import { Keyring } from "@m365mcp/broker/src/state.ts";
import { baseScopes, rights } from "@m365mcp/graph/src/catalog.ts";
import { signInProfile } from "@m365mcp/graph/src/profile.ts";
import { MailReader } from "@m365mcp/graph/src/transport.ts";
import { acceptedSummary, choiceAssets, describeChoice, renderChoices, review, startSummary, subtitle } from "./consent.ts";
import { cursors } from "./cursors.ts";
import { effects } from "./effects.ts";
import { guestModules } from "./guest-modules.ts";
import { programs, type ProgramEnv } from "./loader.ts";
import { programRight } from "./program-policy.ts";
import { mcp, serverInfo } from "./mcp.ts";

type Env = BrokerEnv & ProgramEnv;
const audience = "https://graph.microsoft.com";

export class M365Broker extends DurableObject<Env> {
  readonly #broker: Broker;

  constructor(ctx: DurableObjectState, env: Env) {
    super(ctx, env);
    const { sql } = ctx.storage;
    const signals = new Signals(ctx.storage);
    const keys = new Keyring(env, audience);
    const pages = cursors(sql, keys);
    const mail = new MailReader(grant => pages.store(grant, "mail"), sql);
    const changes = effects(sql, keys, mail, [], signals);
    const runtime = programs(ctx.storage, env, mail, guestModules, signals);
    this.#broker = new Broker(ctx.storage, env, {
      signals, name: serverInfo.title, subtitle, startSummary,
      audience, baseScopes, renderChoices, choiceAssets, describeChoice, review,
      rights: runtime.enabled ? [...rights, programRight] : rights,
      profile: signInProfile,
      approval: { ...changes.approval, acceptedSummary },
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
        runtime.invalidate(lineage);
        mail.invalidate(lineage);
        pages.invalidate(lineage);
        changes.invalidate(lineage, retire);
      },
      handle: (request, grant) => mcp(request, grant, mail, pages.store(grant, "discovery"), changes, runtime),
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
