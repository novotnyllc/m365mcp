import type { ChangeContract } from "./change.ts";
import { changes as taskChanges } from "./changes/tasks.ts";
import type { ReadContract } from "./contracts.ts";
import { reads as files } from "./reads/files.ts";
import { reads as mail } from "./reads/mail.ts";
import { reads as meetings } from "./reads/meetings.ts";
import { reads as onenote } from "./reads/onenote.ts";
import { reads as tasks } from "./reads/tasks.ts";
import { reads as teams } from "./reads/teams.ts";

// Explicit catalog evidence only. Runtime grants are selected independently.
export const extraReads: readonly ReadContract[] = [...files, ...mail, ...meetings, ...onenote, ...tasks, ...teams];
export const extraChanges: readonly ChangeContract[] = taskChanges;
