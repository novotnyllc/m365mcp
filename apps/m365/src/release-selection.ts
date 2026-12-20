import { extraChanges, extraReads } from "@m365mcp/graph/src/registry.ts";
import { describeChoice } from "./consent.ts";
import { programSupported } from "./program-policy.ts";
import { compileSelection } from "./registration.ts";

// Offline release preflight and installer input. The deployed mail entry point
// never imports this module. The request, bindings and tenant policy cannot
// add operations to this build-time selection.
export const release = compileSelection({
  reads: extraReads, changes: extraChanges, removal: true, search: true,
  programReads: extraReads.filter(programSupported),
});

for (const right of [...release.rights, ...release.programRights]) {
  for (const locale of ["en", "es", "ja"]) {
    const { label, description } = describeChoice(right, locale);
    if (!label.trim() || !description.trim()) throw new Error("Missing release consent text");
  }
}

export const delegatedScopes = release.delegatedScopes;
