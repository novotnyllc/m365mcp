import type { ChangeContract } from "./change.ts";
import { changes as mailChanges } from "./changes/mail.ts";
import { changes as taskChanges } from "./changes/tasks.ts";
import type { ReadContract } from "./contracts.ts";
import { reads as calendar } from "./reads/calendar.ts";
import { reads as excel } from "./reads/excel.ts";
import { reads as files } from "./reads/files.ts";
import { reads as mail } from "./reads/mail.ts";
import { reads as meetings } from "./reads/meetings.ts";
import { reads as onenote } from "./reads/onenote.ts";
import { reads as people } from "./reads/people.ts";
import { reads as sharepoint } from "./reads/sharepoint.ts";
import { reads as tasks } from "./reads/tasks.ts";
import { reads as teams } from "./reads/teams.ts";

// Explicit catalog evidence only. Runtime grants are selected independently.
export const extraReads: readonly ReadContract[] = [...calendar, ...excel, ...files, ...mail, ...meetings, ...onenote, ...people, ...sharepoint, ...tasks, ...teams];
export const extraChanges: readonly ChangeContract[] = [...mailChanges, ...taskChanges];
