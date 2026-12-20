import { defineRead, type ReadContract } from "../contracts.ts";
import { scheduleSpecs } from "../teams-schedule.ts";

export const scheduleReads: readonly ReadContract[] = scheduleSpecs().map(defineRead);
