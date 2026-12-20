// Offline review only. These typed reads require a new search snapshot before
// they can participate in the application. Never infer IDs from names or URLs.
export const candidates = Object.freeze(([
  { op: "files.drive.root.search", revision: "1", field: "name", queryArg: "q", output: "title" },
  { op: "sharepoint.sites.search", revision: "1", field: "displayName", queryArg: "query", output: "reference" },
  { op: "onenote.groups.pages", revision: "1", field: "title", output: "reference" },
  { op: "onenote.sites.pages", revision: "1", field: "title", output: "reference" },
  { op: "onenote.me.pages", revision: "1", field: "title", output: "title" },
] as const).map(spec => Object.freeze(spec)));

export function candidateGuidance(sources: ReadonlyMap<string, unknown>) {
  return (sources.has("files.drive.root.search") ?
    " Supply driveId only for drive search. The service can match beyond names. Results have no ID." +
    " Use trimmed NFKC text without @." : "") +
    (sources.has("sharepoint.sites.search") ?
      " Site search matches organization keywords beyond names. Use NFKC words of letters, digits and marks separated by single spaces (2–80 UTF-16 units total)," +
      " without AND, OR, NOT, NEAR, ONEAR or XRANK. Site references require a separate site check." : "") +
    (sources.has("onenote.me.pages") ?
      " Accessible page titles include own and shared notebooks and have no ID." : "") +
    (sources.has("onenote.groups.pages") ? " Group page titles require verified direct membership." : "") +
    (sources.has("onenote.sites.pages") ? " Site page titles require a checked organization site." : "");
}
