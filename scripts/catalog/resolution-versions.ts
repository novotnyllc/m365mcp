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
    "0c90e9ea5b19c118d435f1b27b2912b4c6e79f3e35b307d9f735758a9b860cec",
    "Both pages specify the worksheet collection, OData and session header. Use the protected item from a listing or exact root lookup and retain the worksheet issuer. Reject continuations."],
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
    "12951871cedcc0657af4d773a55213b0e9920fa7c28e9539141e4feaeb0beb00",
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
    "afa9e7ce26f16cb5abb744e652f95113e48d58d28904397a60f3bcaaa3534513",
    "Default folder only. Both return the newly created contact for the given name and surname."],
  ["me.CreateContactFolders", ["people.contacts.createFolder"],
    "35a7f99e5100046960939ba7edf7895c03260183cd882f8bff5489d102ee2c06",
    "Top-level folder only, with display name and the created folder receipt."],
  ["me.CreateMailFolders", ["mail.folders.create"],
    "c194b8eadd9c744f34520cc5740256b690d948ece6a367306e4d057b53562285",
    "Top-level mail folder with a display name and a created folder receipt. No custom parent or folder reclassification."],
  ["me.outlook.CreateMasterCategories", ["mail.categories.create"],
    "0de99042e1bdfcc0ef40133d2fb33c32caa26152c75dfe85cc1a67b052329361",
    "Create one category with a display name and preset color. The same category object is returned."],
  ["me.outlook.UpdateMasterCategories", ["mail.categories.recolor"],
    "8c6b5f318913f3b2e1a4f8fd42d725fe8d00c20c871fc51cbd3963cf4e42153c",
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
    "d7f0b3afc3dd6bd916c1c14625c2eb08a50a3ac184a702001c2e5aec8f989990",
    "Create a personal list by display name. Differences in application permissions do not affect delegated access."],
  ["me.todo.lists.UpdateTasks", ["tasks.todo.renameTask", "tasks.todo.completeTask"],
    "5d5d1ed4d3ab22438e33a6d92dc35c7006036a0ca2c7064fe74cb4e0c0dca1af",
    "Same list and task reread. Rename and literal completion are independent rights with distinct fields."],
  ["planner.CreateTasks", ["tasks.planner.createTask"],
    "60cb170c532804c0f76e8c1654e8a720cd9c9d22ef307b01d66d76724389db46",
    "Use the verified plan as parent. Supply only title, without bucket or assignee changes."],
  ["planner.CreateBuckets", ["tasks.planner.createBucket"],
    "5f58b4a3c35e4766f0b448a7137e5b622e6542dd889f4673d94b53bc4e1bd024",
    "Same verified plan, name and fixed ordering hint. Return a bucket bound to the same plan."],
  ["planner.UpdateTasks", ["tasks.planner.renameTask", "tasks.planner.completeTask"],
    "89f87ff9edf1821d7153fd812d8f0778a1d51743e615d36a871b9b60fde4dc10",
    "Both require If-Match and return no content by default. Only title or fixed completion is approved, with separate grants."],
  ["planner.UpdateBuckets", ["tasks.planner.renameBucket", "tasks.planner.moveBucket"],
    "393bb39e9527427db9e00efb74be3997952ef4db390133d007d5f0467d8ded47",
    "Both versions require If-Match. Rename uses only name and default no content. Order uses only a derived orderHint, two protected buckets in one plan and a returned representation."],
  ["planner.tasks.UpdateBucketTaskBoardFormat", ["tasks.planner.moveInBucket"],
    "30f4e84fe88d8b363bb2d254174596d0e4ee15e0cd11e82cd84354a90867b01e",
    "Same Basic task, bucket and anchor checks. Both pages require If-Match and support the returned bucket order representation."],
  ["planner.tasks.UpdateProgressTaskBoardFormat", ["tasks.planner.moveInProgress"],
    "226e950670015ffcbe7bfaac88e99ed68d7fd466c3371a3ff0bee39192a0265b",
    "Both progress formats support the same conditional orderHint update and returned representation. Require the same progress group."],
  ["planner.tasks.UpdateAssignedToTaskBoardFormat", ["tasks.planner.moveUnassigned"],
    "c9e87b45944e489150a339902d0fd23567bdab4104cfea3a2d3127a1d5f31020",
    "Both views support the same conditional unassignedOrderHint and returned representation. No assignees or overrides allowed."],
  ["planner.tasks.UpdateDetails", ["tasks.planner.addStep", "tasks.planner.checkStep"],
    "0100d60491d35e743031025dff2fc8f94f1a863749efd5b9b8d12dd1ce077403",
    "Both require the details ETag. New steps use default no content. Existing steps require the returned representation and a matching reread."],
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
