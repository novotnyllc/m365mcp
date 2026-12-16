// Run only against the offline capture. Review every manifest diff before accepting a pin.
import { readFileSync, writeFileSync } from "node:fs";
import { createHash } from "node:crypto";
import assert from "node:assert/strict";
const file = new URL("../../infra/m365-effects.json", import.meta.url);
const policy = JSON.parse(readFileSync(new URL("m365-permissions.json", file)));
const descriptorHash = (data) => createHash("sha256").update(data).digest("hex");
const reasons = {
  mutable: "Needs a version-bound target or a dedicated approval summary",
  handoff: "Can transfer a URL, binary, attachment, stream or callback",
  compound: "Requires a nested body or multiple operations",
  lookup: "Requires a dedicated meeting URL filter",
  text: "Uses a specialized response format",
};
const excluded = {
  handoff:
    "download-bytes get-upload-url get-download-url get-onenote-notebook-from-web-url get-mail-message-mime get-shared-mailbox-message-mime get-mail-attachment-content get-shared-mailbox-attachment-content list-mail-attachments list-shared-mailbox-attachments get-meeting-recording-content get-adhoc-call-transcript-content get-meeting-transcript-content list-drive-item-thumbnails create-upload-session create-subscription reauthorize-subscription update-subscription create-drive-item-preview create-drive-item-share-link create-mail-attachment-upload-session create-calendar-event-attachment-upload-session parse-teams-url",
  compound:
    "graph-batch get-schedule find-meeting-times get-presences-by-user-id copilot-retrieve search-query get-mail-tips",
  lookup: "list-online-meetings",
  text: "get-onenote-page-content get-sharepoint-site-onenote-page-content read-mail-text",
};
const approved = new Set(["send-mail", "create-calendar", "create-todo-task-list"]);
const projected = new Set(["list-mail-messages", "get-calendar-view"]);
export function registry(data, image) {
  const [full, read] = JSON.parse(data);
  const all = new Map(full.map((t) => [t.name, t]));
  assert.equal(all.size, full.length);
  assert.equal(new Set(read.map((t) => t.name)).size, read.length);
  for (const t of read) assert.deepEqual(t, all.get(t.name));
  const operations = {};
  for (const group of policy.groups)
    for (const level of ["read", "write"]) {
      for (const name of group[level]?.tools ?? []) {
        const tool = all.get(name);
        assert(tool && !Object.hasOwn(operations, name), name);
        assert.equal(
          read.some((t) => t.name === name),
          level === "read",
        );
        const effect = group.id === "send" || group.id === "shared-send" ? group.id : level;
        const reason =
          Object.keys(excluded).find((k) => excluded[k].split(" ").includes(name)) ??
          (level === "write" && !approved.has(name) ? "mutable" : undefined);
        const entry = (operations[name] = { area: group.id, effect });
        if (reason) {
          entry.withheld = reason;
          continue;
        }
        const schema = tool.inputSchema;
        assert.equal(schema.type, "object");
        assert(!JSON.stringify(schema).includes('"$ref"'));
        if (level === "write") {
          assert.equal(schema.properties.body.type, "object");
          entry.approval = true;
        } else {
          if (projected.has(name)) entry.projection = ["list-mail-messages", "search-sharepoint-sites"].includes(name) ? "mail" : "calendar";
          entry.required = schema.required ?? [];
          entry.optional = [
            "top",
            "skip",
            "size",
            "from",
            ...(["list-mail-messages", "search-sharepoint-sites"].includes(name) ? ["search"] : []),
          ].filter((k) => Object.hasOwn(schema.properties, k));
          for (const key of entry.required) assert.equal(schema.properties[key]?.type, "string", key);
          entry.description = tool.description
            .split(/\. |[\n💡]/u)[0]
            .replace(/\b[a-z]+(?:-[a-z]+){2,}\b/g, "the related operation")
            .slice(0, 150)
            .trim();
        }
      }
    }
  assert.equal(Object.keys(operations).length, full.length);
  return { image, descriptors: descriptorHash(data), reasons, operations };
}
if (import.meta.main) {
  const pin = /param upstreamDigest string = '([a-f0-9]{64})'/.exec(
    readFileSync(new URL("main.bicep", file), "utf8"),
  )[1];
  const data = readFileSync(process.argv[2]);
  const reviewed = registry(data, pin);
  if (process.argv[3] === "--write") {
    const { operations, ...header } = reviewed;
    const entries = Object.entries(operations).map(
      ([k, v]) => "    " + JSON.stringify(k) + ": " + JSON.stringify(v),
    );
    writeFileSync(
      file,
      JSON.stringify(header, null, 2).slice(0, -2) +
        ',\n  "operations": {\n' +
        entries.join(",\n") +
        "\n  }\n}\n",
    );
  } else assert.deepEqual(reviewed, JSON.parse(readFileSync(file)));
}
