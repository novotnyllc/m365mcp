import { Broker, type BrokerEnv } from "@m365mcp/broker/src/oauth.ts";
import { Signals } from "@m365mcp/broker/src/signals.ts";
import { Keyring } from "@m365mcp/broker/src/state.ts";
import { baseScopes, rights } from "@m365mcp/graph/src/catalog.ts";
import { signInProfile } from "@m365mcp/graph/src/profile.ts";
import { MailReader } from "@m365mcp/graph/src/transport.ts";
import { acceptedSummary, choiceAssets, describeChoice, groupChoice, renderChoices, review, startSummary, subtitle } from "./consent.ts";
import { cursors } from "./cursors.ts";
import { effects } from "./effects.ts";
import type { Registration } from "./registration.ts";
import { programs, type ProgramEnv } from "./loader.ts";
import { programRight } from "./program-policy.ts";
import { mcp, serverInfo } from "./mcp.ts";

export type Env = BrokerEnv & ProgramEnv;
const audience = "https://graph.microsoft.com";

export function createApplication(storage: DurableObjectStorage, env: Env,
  guestModules: Parameters<typeof programs>[3], selected?: Registration, expandedPolicy?: string) {
  const { sql } = storage;
  const signals = new Signals(storage);
  const keys = new Keyring(env, audience);
  const pages = cursors(sql, keys);
  const mail = new MailReader(grant => pages.store(grant, "mail"), sql, selected?.reads);
  const changes = effects(sql, keys, mail, selected?.changes, signals);
  const runtime = programs(storage, env, mail, guestModules, signals, selected);
  const choices = selected?.rights ?? rights;
  // Keep the original Worker env and its binding receivers intact. Only the
  // broker needs the expanded policy, never the Loader or a request handler.
  const brokerEnv: BrokerEnv = expandedPolicy === undefined ? env : {
    ISSUER: env.ISSUER, ENTRA_CLIENT_ID: env.ENTRA_CLIENT_ID, ENTRA_OIDC: env.ENTRA_OIDC,
    ENTRA_OIDC_ISSUER: env.ENTRA_OIDC_ISSUER, ENTRA_OIDC_SUBJECT: env.ENTRA_OIDC_SUBJECT,
    BROKER_KEYS: env.BROKER_KEYS, BROKER_POLICY: expandedPolicy,
  };
  return new Broker(storage, brokerEnv, {
    signals, name: serverInfo.title, subtitle, startSummary,
    audience, baseScopes, renderChoices, choiceAssets, describeChoice, groupChoice, review,
    rights: runtime.enabled ? [...choices, programRight, ...(selected?.programRights ?? [])] : choices,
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
    handle: (request, grant) => mcp(request, grant, mail, pages.store(grant, "discovery"), changes, runtime,
      selected && { selected, searchStore: pages.store(grant, "search") }),
  });
}
