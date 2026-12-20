import { describeChoice } from "./consent.ts";
import { programRight } from "./program-policy.ts";
import { releasePins } from "./release-pins.ts";
import { pinnedRelease } from "./release-snapshot.ts";

// Only the separate expanded entry point and installer use this build-time selection.
export const release = pinnedRelease(releasePins);

export const locales = Object.freeze(["en", "es", "ja"] as const);
for (const right of [...release.rights, programRight, ...release.programRights]) {
  for (const locale of locales) {
    const { label, description } = describeChoice(right, locale);
    if (!label.trim() || !description.trim()) throw new Error("Missing release consent text");
  }
}

export const delegatedScopes = release.delegatedScopes;
