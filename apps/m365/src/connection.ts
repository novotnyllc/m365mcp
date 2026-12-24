import type { Grant } from "@m365mcp/broker/src/oauth.ts";
import { abilities, abilityScopes, scopesFor, type Ability } from "@m365mcp/graph/src/abilities.ts";

export type Connection = Grant & { abilities: readonly Ability[] };

// Everything above the broker sees only the scopes of what is turned on, never the wider set in Microsoft's token.
export function connection(grant: Grant): Connection {
  const { scopes, selected } = grant;
  // Connections made before individual choices approved their whole level.
  const on = abilities.filter(ability => selected ? selected.includes(ability) : abilityScopes[ability].every(scope => scopes.includes(scope)));
  const visible = scopesFor(on);
  return { ...grant, scopes: visible, abilities: on };
}

export const canChange = ({ abilities }: Connection) => abilities.some(ability => !ability.endsWith(".read"));
