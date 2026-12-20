import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { template } from "./docs.ts";
import type { Evidence, families } from "./families.ts";
import type { ChangeTransport, resolveSources, Transport } from "./resolution.ts";

type Decision = ReturnType<typeof resolveSources>[number];
type Review = readonly [operation: string, authorities: readonly string[], contractDigest: string, reason: string];

// These pairs describe the same bounded task through the selected stable
// transport. The alternate never becomes a second callable endpoint. Each
// digest covers the complete ordered transports, including each sibling's
// independent authority, projection, request constraints and nested helpers.
const pairs: readonly Review[] = [
  ["api/nameditem-list.md#GET /me/drive/items/{}/workbook/names", ["excel.names.list"],
    "9e0249af4e96f8647ba7734d296baf13866ba96933c960c5fafd9a5d524804e4",
    "Both pages specify the named item collection, OData and session header. Retain the item ID and nonpersistent session. Reject continuations."],
  ["api/worksheet-list.md#GET /me/drive/items/{}/workbook/worksheets", ["excel.worksheets.list"],
    "b6fabaebebc077b1a808a883dfbdd5d05a07bda3851fb6a27b63e2bc18bae5c3",
    "Both pages specify the worksheet collection, OData and session header. Retain the protected item and worksheet issuer. Reject continuations."],
  ["me.GetPhotoContent", ["people.profile.image"],
    "c0dfc100bbf54748c035d72cb619452ef540e992b1dfef4c8ceb87d51d573d09",
    "Both user permission tables include User.Read. The signed-in photo returns binary content or 404 with no metadata or paging."],
  ["me.contacts.GetPhotoContent", ["people.contacts.image"],
    "98722928f877bb3a1f315bbb39ee0f0117835ed297dbf7419a2a492bb89cbcbc",
    "Both contact tables require Contacts.Read. The same protected contact selects one photo and the result stays JPEG-only."],
  ["api/profilephoto-get.md#GET /me/contactfolders/{}/contacts/{}/photo/$value", ["people.contacts.folderImage"],
    "1c702abba485dbb1c62fd3c1be56b5733a95e59a8a39c9bdc36f4e8b33488166",
    "Both pages spell the same contactfolders route and require Contacts.Read. Retain the custom folder and its protected contact."],
  ["me.onlineMeetings.GetTranscriptsContent", ["meetings.transcripts.content"],
    "f6218519787cf93b23ff687c91a81f31f7a7fd8fb059af0ef5e9cc0a11a959e9",
    "Both transcript content sections support text/vtt with the same attribution restriction. Preserve the meeting and transcript chain without a fallback format."],
  ["api/driveitem-search.md#GET /drives/{}/root/search(q='{}')", ["files.drive.root.search"],
    "e8f8442e39f4f94e5b0e9d29d6358727f360fd0e25fbb326b5465b447af21a4a",
    "Both document a drive-root search by q, select and top with nextLink paging. Preserve the drive reference, location and four metadata fields."],
  ["me.GetNotes", ["mail.notes.get"],
    "b27d50a8da4c8c62bd57a77a2b478598a66f96587d7baceccccf28eaac822cc3",
    "Both note-get pages select a single note from the signed-in user's notes by protected ID and support the same metadata projection."],
  ["me.notes.ListAttachments", ["mail.notes.attachments"],
    "68df12f9aed0470ebabdf578880ee94fa18dbb41d74dbf3526153c0228d7e3d9",
    "Both attachment collections support select under the same protected note. Request no top and preserve service-provided continuations."],
  ["me.todo.lists.tasks.UpdateChecklistItems", ["tasks.todo.renameStep", "tasks.todo.checkStep"],
    "6b94a543e81cb5b843153385d8f79cc499acce7e55e51fe167a9703f58171d46",
    "Both To Do routes reread the protected step and PATCH displayName or isChecked separately. Both return the updated step. Neither guarantees If-Match."],
  ["me.ListNotes", ["mail.notes.list"],
    "397ab7633b3d1e8f1e77ca267aeb40785d69c8256886eb92813868b2769a55fb",
    "Both list signed-in notes and document select, top and nextLink. Expose only a note reference, subject and last modification time."],
  ["me.onenote.GetPagesContent", ["onenote.text", "onenote.sharedText"],
    "8aa58df6fea1e82a3d593135efbe414d03931156c886b66235272eb5de4e3c2a",
    "Both pages document HTML at the content selector. Preserve the distinct owner and shared-page grants and their page issuers."],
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

const notes = new Map([
  ["me.ListNotes", "beta:api/user-list-notes.md#GET /me/notes"],
  ["me.GetNotes", "beta:api/note-get.md#GET /me/notes/{}"],
  ["me.notes.ListAttachments", "beta:api/note-list-attachments.md#GET /me/notes/{}/attachments"],
]);
// These beta notes routes are documented without generated operations.
// Keep the actual page key rather than inventing a beta operation ID.
function alternateId(operation: string) {
  return notes.get(operation) ?? "beta:" + operation;
}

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
    const operation = t.operationId.replace(/^v1\.0:/, "");
    const a = index.get("v1.0:" + operation);
    const b = index.get(alternateId(operation));
    if (a && b?.source.kind === "documentation") {
      const request = template(t.method, t.path);
      assert(t.version === "v1.0" && t.method === "GET" && t.effect === "read" && (a.source.kind === "documentation"
          ? t.operationId === a.source.id && a.source.documentation === t.documentation && a.source.request === request
          : notes.has(operation) && a.source.operationId === operation && a.source.path === t.path &&
            a.source.method === t.method && a.source.documentation.includes(t.documentation)) &&
        b.source.documentation === t.documentation && b.source.request === request &&
        a.group === b.group && a.group.status === "review" && [a.source, b.source].every(s => {
          const page = s.version + ":api/" + t.documentation + ".md";
          return s.scopes.includes(t.scope) &&
            evidence.apiRequests?.get(page)?.has(request) && evidence.pageScopes.get(page)?.includes(t.scope) &&
            !evidence.unsupported?.has(page);
        }), "different documentation proof " + t.id);
      return b.source.id;
    }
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
    const other = byId.get(alternateId(operation));
    const documented = operation.startsWith("api/");
    const twin = primary?.kind === "twin" && documented;
    assert(primary?.kind === (twin ? "twin" : documented ? "omission" : "selected") && primary.transportId && other?.kind === "pending" && reason.trim(),
      "overlapping or unverified alternate " + operation);
    assert.deepEqual([primary.transportId, ...(primary.siblings ?? [])], authorities, "authority set changed " + operation);
    const helpers = new Set<string>();
    const contracts = authorities.map(id => {
      const t = registry.get(id);
      if (twin) {
        // All four pages are independently required. The stable twin does
        // not infer a beta twin when a permission differs on either page.
        assert(t && !("role" in t) && t.method === "GET" && t.version === "v1.0" && t.authority === id &&
          (id === "excel.names.list" || id === "excel.worksheets.list") && t.scope === "Files.ReadWrite" &&
          t.paging === "page" && t.effect === "read" && primary.evidence, "invalid workbook twin");
        const stable = byId.get(t.operationId);
        const beta = byId.get(match(t));
        assert(stable?.kind === "omission" && beta?.kind === "alternate" && stable.transportId === id &&
          beta.transportId === id && stable.preflights?.length === 3 &&
          index.get(t.operationId)?.group === index.get(primary.sourceId)?.group,
        "missing workbook selection or alternate");
        assert.equal(match({ ...t, documentation: primary.evidence, operationId: primary.sourceId }), other.sourceId);
        for (const helper of stable.preflights) {
          const lookup = byId.get(helper);
          assert(lookup && lookup.kind !== "excluded", "missing workbook helper");
          helpers.add(helper);
        }
        return t;
      }
      assert(t && t.operationId === (documented ? primary.sourceId : operation) && t.authority === id &&
        t.documentation === primary.evidence && match(t) === other.sourceId, "unverified transport " + id);
      if (!("role" in t)) {
        assert(t.method === "GET" && t.effect === "read" && !primary.preflights?.length, "unverified read helpers");
        return t;
      }
      assert(t.role === "change" && !documented, "unexpected change " + id);
      for (const lookup of t.preflights) {
        assert(lookup.authority === id && lookup.consumer === operation && lookup.method === "GET" &&
          primary.preflights?.includes("v1.0:" + lookup.operationId), "unbound lookup " + id);
        helpers.add(match(lookup));
      }
      return t;
    });
    assert.equal(createHash("sha256").update(JSON.stringify(contracts)).digest("hex"), digest,
      "review changed transport or preflight " + operation);
    byId.set(other.sourceId, { ...primary, sourceId: other.sourceId, kind: twin ? "twin" : "alternate", reason, preflights: [...helpers] });
  }
  return [...byId.values()];
}
