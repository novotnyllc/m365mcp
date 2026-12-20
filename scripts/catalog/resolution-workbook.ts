import assert from "node:assert/strict";
import type { Transport } from "./resolution.ts";
import type { Source } from "./families.ts";

const item = "/me/drive/items/{driveItem-id}";
const steps = [
  ["GET", item, "driveitem-get", "Files", "read", null],
  ["POST", item + "/workbook/createSession", "workbook-createsession", "Excel", "create session", { persistChanges: false }],
  ["POST", item + "/workbook/closeSession", "workbook-closesession", "Excel", "close session", null],
] as const;

// These calls are private to a single non-persistent workbook read. They do not
// grant a file read or independently authorize either session endpoint.
export function workbookEvidence(transport: Transport, topic: string,
  lookup: (id: string) => { source: Source; group: { status: string; effect: string } } | undefined,
  pages: ReadonlyMap<string, readonly string[]>) {
  const { workbookHelpers } = JSON.parse(transport.preconditions);
  if (topic !== "Excel") {
    assert(workbookHelpers === undefined, "unexpected workbook helpers");
    return;
  }
  assert(transport.path.startsWith(item + "/workbook/") && transport.method === "GET" &&
    transport.version === "v1.0" && transport.scope === "Files.ReadWrite" && transport.effect === "read" &&
    transport.target === "me" && transport.authority === transport.id, "unreviewed workbook consumer");
  const expected = steps.map(([method, path, documentation, area, effect, body]) => {
    const normalized = path.replace("{driveItem-id}", "{}");
    const page = "v1.0:api/" + documentation + ".md";
    const operationId = page + "#" + method + " " + normalized;
    const row = lookup(operationId);
    assert(row && row.group.status === "review" && row.group.effect === effect &&
      row.source.topic === area && row.source.kind === "documentation" && row.source.version === "v1.0" &&
      row.source.id === operationId && row.source.documentation === documentation &&
      row.source.method === method && row.source.path === normalized &&
      row.source.scopes.includes(transport.scope) && pages.get(page)?.includes(transport.scope),
    "unverified workbook helper " + operationId);
    return { operationId, version: "v1.0", method, path, documentation, scope: transport.scope,
      consumer: transport.operationId, authority: transport.id, body };
  });
  assert.deepEqual(workbookHelpers, expected, "workbook helper drift");
  return expected.map(step => step.operationId);
}
