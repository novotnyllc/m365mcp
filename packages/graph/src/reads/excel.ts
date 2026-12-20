import type { ReadContract } from "../contracts.ts";

// No Excel route is exposed. A workbook read under the signed-in user's drive takes a raw drive item ID. This contract cannot
// yet bind that ID to a reviewed Files read, so it cannot rule out a shared item stored in another drive or a non-workbook file.
// It also sends no session header, and Microsoft documents that sessionless calls persist changes. Worksheet and comment IDs
// are brace-wrapped and fall outside the accepted ID grammar.
export const reads: readonly ReadContract[] = Object.freeze([]);
