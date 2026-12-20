import type { ReadContract } from "./contracts.ts";
import { reads as meetings } from "./reads/meetings.ts";

// Explicit catalog evidence only. Runtime grants are selected independently.
export const extraReads: readonly ReadContract[] = [...meetings];
