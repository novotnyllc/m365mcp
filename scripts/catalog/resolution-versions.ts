import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import type { Evidence, families } from "./families.ts";
import type { ChangeTransport, resolveSources, Transport } from "./resolution.ts";

type Decision = ReturnType<typeof resolveSources>[number];
type Review = readonly [operation: string, authorities: readonly string[], contractDigest: string, reason: string];

// These pairs describe the same bounded task through the selected stable
// transport. The alternate never becomes a second callable endpoint. Each
// digest covers the complete ordered transports, including each sibling's
// independent authority, projection, request constraints and nested helpers.
const pairs: readonly Review[] = [
  ["me.calendar.CreateEvents", ["calendar.appointment", "calendar.invite"],
    "6a89eab3ebbe5e540e8eecc23049c3c133a35664d09e48604a76d5b0dc4cffb9",
    "Default-calendar owner and attendee-free or invitation choices stay separate. Both requests return the new event with recurrence."],
  ["me.calendars.CreateEvents", ["calendar.named.appointment", "calendar.named.invite"],
    "58a7ac78582f4b634445995d4e5f9330337c3aa96c94ef0dadc59986d79830fb",
    "Named owned calendar, never shared. The protected calendar and two invitation choices are unchanged."],
  ["me.CreateContacts", ["people.contacts.create"],
    "9ec1839ed111f08b72fad31d3301d1bcbd9be0093880a9aa7d1e498d7a4c9b41",
    "Default folder only. Both return the newly created contact for the given name and surname."],
  ["me.CreateContactFolders", ["people.contacts.createFolder"],
    "4f5f44c14132dbb1aaf67f3262084c754bfb7eb0cf78f33ec96a4f412987e4ea",
    "Top-level folder only, with display name and the created folder receipt."],
  ["me.CreateMailFolders", ["mail.folders.create"],
    "b4212f43586a443bac7c842ecdf808f02f99b9d24f0d25b55959a98025746daa",
    "Top-level mail folder with a display name and a created folder receipt. No custom parent or folder reclassification."],
  ["me.outlook.CreateMasterCategories", ["mail.categories.create"],
    "9ed981348cd6ebb59f9da8b7a7a65a9ee72291e085edd1b7c71b7dc488625de4",
    "Create one category with a display name and preset color. The same category object is returned."],
  ["me.outlook.UpdateMasterCategories", ["mail.categories.recolor"],
    "0b9e401b12e2f326e2869743a604e40cd78986bb2c3b73936da1094db131f6b9",
    "Recheck the same protected category and change only its preset color. Both pages define the same 25 colors."],
  ["me.onenote.CreateNotebooks", ["onenote.createNotebook"],
    "2c0e8bddd078f635a4878842f074bdc4b31f50fe111500dd9dffb147b3ec23d6",
    "Create a private notebook by display name and require an owner receipt. No destination or sharing parameters."],
  ["me.onenote.notebooks.CreateSections", ["onenote.createSection"],
    "fee8c628ba47c00baae376744ca6f53234d5c48665a1b987e4befbaf0aaa6cf7",
    "Create a named child of an owner-verified notebook. The descriptions refer to the same OneNote section type."],
  ["me.onenote.notebooks.CreateSectionGroups", ["onenote.createSectionGroup"],
    "b914d41c3be5b9e5dd0d39c8f28d68317a9d8f823eb3608133a532c07fed68ce",
    "Create only a named group within an owner-verified notebook and return that group."],
  ["me.todo.CreateLists", ["tasks.todo.createList"],
    "6e9455ac1b84316b7c71037131e58125ad6fdd03c8ce8b4422984a681aa7d03d",
    "Create a personal list by display name. Differences in application permissions do not affect delegated access."],
  ["me.todo.lists.UpdateTasks", ["tasks.todo.renameTask", "tasks.todo.completeTask"],
    "f3c9793aee6fa58bc9169940022bc4e5d268bbd2b4e7cab471c537d84c27a734",
    "Same list and task reread. Rename and literal completion are independent rights with distinct fields."],
  ["planner.CreateTasks", ["tasks.planner.createTask"],
    "ad0ba463688a245ac68b9e59c075c5fb0843e8191661b1ae0c7e4e34f42d0254",
    "Use the verified plan as parent. Supply only title, without bucket or assignee changes."],
  ["planner.CreateBuckets", ["tasks.planner.createBucket"],
    "29fe781a0f3d12b460201e79b4921bac86fc741aea9398092224aee6e252e3f5",
    "Same verified plan, name and fixed ordering hint. Return a bucket bound to the same plan."],
  ["planner.UpdateTasks", ["tasks.planner.renameTask", "tasks.planner.completeTask"],
    "58b66f934612f2ecde6121792107355e084d20ef5bbbb5ae105ad91e95531520",
    "Both require If-Match and return no content by default. Only title or fixed completion is approved, with separate grants."],
  ["planner.tasks.UpdateDetails", ["tasks.planner.addStep"],
    "66b4b9092690a3533c19c90b27499abd9816cb249db4ecea9c3630f00c3eec4e",
    "Read task and details separately. Both pages require the details ETag, allow checklist updates and default to no content. Rich text is outside this request."],
  ["sites.lists.CreateItems", ["sharepoint.items.create"],
    "ca2dccad57c5af7221be3ee17fe8de4df06a1cf24dc9cbfa1ead12f52110f0f6",
    "Verify the generic list and text column. Only fields.Title is sent and the created item ID is checked."],
  ["sites.lists.items.UpdateFields", ["sharepoint.items.rename"],
    "feac9a4967318fc3a3721b26547a40a73d8b3e2da66ecc424c6db34d1431f553",
    "Both document the fields endpoint and If-Match. Verify the generic list, text column and item before changing Title alone."],
];

export function reviewedVersions(groups: ReturnType<typeof families>, decisions: Decision[],
  evidence: Evidence, transports: readonly (Transport | ChangeTransport)[],
  pins: { metadata: { "v1.0": { sha256: string }; beta: { sha256: string } }; docs: { sha256: string } },
  reviews = pairs) {
  assert(pins.metadata["v1.0"].sha256 === "6e5794f5885c391b0d3cee1d966451f55a283fbf947fcd2c51445ee9d8fe0497" &&
    pins.metadata.beta.sha256 === "e806689896407722e42169e4ab880b8debc59fc32f1fdc9ab78867d1370dbdb2" &&
    pins.docs.sha256 === "5f9947f3960628796f9ca54fb3b0f84f9e4bd89fe1e78f0d4a5536f078eb0f96",
  "review alternate version declarations and documentation again");
  const index = new Map(groups.flatMap(group => group.members.map(({ source }) => [source.id, { group, source }] as const)));
  const registry = new Map(transports.map(t => [t.id, t]));
  const byId = new Map(decisions.map(d => [d.sourceId, d]));
  assert(byId.size === decisions.length && registry.size === transports.length, "duplicate version input");

  function match(t: Transport) {
    const a = index.get("v1.0:" + t.operationId);
    const b = index.get("beta:" + t.operationId);
    assert(a && b && a.group === b.group && a.group.status === "review" &&
      a.source.kind === "operation" && b.source.kind === "operation", "different version family " + t.id);
    const left = a.source;
    const right = b.source;
    assert(t.version === "v1.0" && left.version === "v1.0" && right.version === "beta" &&
      left.selector === right.selector && left.body === right.body &&
      [left, right].every(s => {
        const page = s.version + ":api/" + t.documentation + ".md";
        const scopes = evidence.pageScopes.get(page + "#" + s.id) ?? evidence.pageScopes.get(page);
        const decision = byId.get(s.id);
        return decision && decision.kind !== "excluded" && s.operationId === t.operationId && s.method === t.method &&
          s.path === t.path && s.documentation.includes(t.documentation) && !evidence.unsupported?.has(page) &&
          s.scopes.includes(t.scope) && scopes?.includes(t.scope) && !evidence.operationEvidence?.get(s.id)?.retirement;
      }), "unverified version evidence " + t.id);
    assert.deepEqual(left.parameters, right.parameters, "different parameters " + t.id);
    const schema = evidence.groupSchemas?.get(left.id);
    assert(schema && schema === evidence.groupSchemas?.get(right.id), "different wire declaration " + t.id);
    return right.id;
  }
  for (const [operation, authorities, digest, reason] of reviews) {
    const primary = byId.get("v1.0:" + operation);
    const other = byId.get("beta:" + operation);
    assert(primary?.kind === "selected" && primary.transportId && other?.kind === "pending" && reason.trim(),
      "overlapping or unverified alternate " + operation);
    assert.deepEqual([primary.transportId, ...(primary.siblings ?? [])], authorities, "authority set changed " + operation);
    const helpers = new Set<string>();
    const contracts = authorities.map(id => {
      const t = registry.get(id);
      assert(t && "role" in t && t.role === "change" && t.operationId === operation && t.authority === id &&
        t.documentation === primary.evidence && match(t) === other.sourceId, "unverified change " + id);
      for (const lookup of t.preflights) {
        assert(lookup.authority === id && lookup.consumer === operation && lookup.method === "GET" &&
          primary.preflights?.includes("v1.0:" + lookup.operationId), "unbound lookup " + id);
        helpers.add(match(lookup));
      }
      return t;
    });
    assert.equal(createHash("sha256").update(JSON.stringify(contracts)).digest("hex"), digest,
      "review changed transport or preflight " + operation);
    byId.set(other.sourceId, { ...primary, sourceId: other.sourceId, kind: "alternate", reason, preflights: [...helpers] });
  }
  return [...byId.values()];
}
