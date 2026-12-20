import { baseScopes, operations as reads, rights as readRights } from "./mail.ts";
import { effectOperations, effectRights } from "./mail-effect-contracts.ts";

export { baseScopes };
export const rights = [...readRights, ...effectRights] as const;
export const operations = [...reads, ...effectOperations] as const;
export const delegatedScopes = [...new Set([...baseScopes, ...rights.flatMap(right => right.scopes)])];
