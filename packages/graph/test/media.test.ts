import assert from "node:assert/strict";
import { DatabaseSync } from "node:sqlite";
import test, { type TestContext } from "node:test";
import { defineRead } from "../src/contracts.ts";
import { createDocument, documentMime } from "../src/documents.ts";
import { MailReader, type GraphGrant } from "../src/transport.ts";
import { itemChildren, listDrives, rootChildren, textRange } from "../src/reads/files.ts";
import { reads as meetingReads } from "../src/reads/meetings.ts";
import { validateJpeg } from "../src/jpeg.ts";
import { readMedia } from "../src/media.ts";
import { readFileBytes } from "../src/bytes.ts";
import { fileEvidence } from "../src/file-evidence.ts";

const tid = "00000000-0000-0000-0000-000000000001";
const siteId = "00000000-0000-0000-0000-000000000002";
const webId = "00000000-0000-0000-0000-000000000003";
const listId = "00000000-0000-0000-0000-000000000004";
const driveId = "b!drive", driveItemId = "item";
const file = {
  name: "notes.txt", file: { mimeType: "text/plain" }, size: 8, id: driveItemId, cTag: "content", eTag: "version",
  parentReference: { id: "folder", driveId }, sharepointIds: { siteId, webId, listId, tenantId: tid },
};

test("file proofs bind site, parent, tenant, content and version without retaining raw metadata", () => {
  const stamp = fileEvidence(file, tid);
  assert.equal(stamp?.kind, "text");
  assert.doesNotMatch(JSON.stringify(stamp), /folder|notes|version/);
  assert.equal(fileEvidence(file, siteId), undefined);
  for (const bad of [{ name: "recording.mp4" }, { name: "renamed.docx.txt" }, { file: { mimeType: "application/zip" } },
    { sharepointIds: { siteId, webId } }, { cTag: null }, { eTag: "" }, { package: {} }, { remoteItem: {} },
    { folder: {} }, { video: {} }, { audio: {} }, { image: {} }, { photo: {} }, { size: 0 },
    { parentReference: { ...file.parentReference, siteId: ["example.sharepoint.com", siteId, tid].join(",") } }]) {
    assert.equal(fileEvidence({ ...file, ...bad }, tid), undefined);
  }
  for (const change of [{ id: "other" }, { eTag: "changed" }, { cTag: "changed" }, { size: 10 },
    { parentReference: { id: "other", driveId } }, { sharepointIds: { ...file.sharepointIds, webId: siteId } }]) {
    assert.notEqual(fileEvidence({ ...file, ...change }, tid)?.digest, stamp?.digest);
  }
});

function streamed(chunks: string[], extra = {}) {
  return new Response(new ReadableStream({
    start(controller) {
      for (const chunk of chunks) controller.enqueue(new TextEncoder().encode(chunk));
      controller.close();
    },
  }), { headers: { "Content-Type": "text/plain; charset=utf-8", ...extra } });
}

test("streamed bodies enforce exact proof length, media type, status, encoding and chunk limits", async () => {
  const stamp = fileEvidence(file, tid);
  assert.ok(stamp);
  const read = (response: Response) => readFileBytes(response, stamp, new AbortController().signal, () => {});
  assert.equal(new TextDecoder().decode(await read(streamed(["ab", "c", "defgh"]))), "abcdefgh");
  for (const invalid of [streamed(["short"]), streamed(["abcdefgh"], { "Content-Length": "4" }),
    streamed(["abcdefgh"], { "Content-Range": "bytes 0-7/8" }), streamed(["abcdefgh"], { "Content-Encoding": "gzip" }),
    streamed(["abcdefgh"], { "Content-Type": "text/html" }), Response.redirect("https://example.invalid")]) {
    await assert.rejects(read(invalid), { code: "provider_error" });
  }
  await assert.rejects(read(streamed(["abcd", "efghi"])), { code: "too_large" });
  await assert.rejects(read(streamed(["a"], { "Content-Length": "999999999" })), { code: "too_large" });
  await assert.rejects(read(streamed(Array(8193).fill(""))), { code: "too_large" });
});

test("stream cancellation unblocks a stalled read and revocation stops later chunks", async () => {
  const stamp = fileEvidence(file, tid);
  assert.ok(stamp);
  let cancelled = false;
  const controller = new AbortController();
  const response = new Response(new ReadableStream({ cancel() { cancelled = true; } }),
    { headers: { "Content-Type": "text/plain" } });
  const pending = readFileBytes(response, stamp, controller.signal, () => {});
  controller.abort();
  await assert.rejects(pending, { name: "AbortError" });
  assert.equal(cancelled, true);
  let checks = 0;
  await assert.rejects(readFileBytes(streamed(["abcd", "efgh"]), stamp, new AbortController().signal, () => {
    if (++checks === 2) throw Error("withdrawn");
  }), /withdrawn/);
});

const base = {
  op: "files.drives.list", topic: "files.items", source: "Fixture", revision: "1", effect: "read",
  label: { en: "Read", es: "Leer", ja: "一覧" }, terms: "rows", description: "List rows.", example: {},
  scope: "Files.Read", version: "v1.0", method: "GET", target: "me", path: "/me/drives",
  operationId: "me.ListDrives", documentation: "drive-list", paging: "page", fields: { id: "driveId" },
} as const;
const drive = defineRead({ ...base, ownDrive: true, produces: { field: "id", kind: "files.drive" } });
const driveRule = { kind: "files.drive", from: [base.op] } as const;
const children = defineRead({ ...base, op: "files.drive.root.children.list", target: "drives",
  operationId: "v1.0:resources/onedrive.md#GET /drives/{}/root/children", documentation: "driveitem-list-children",
  path: "/drives/{drive-id}/root/children", args: { driveId: "driveId" }, ids: { "drive-id": "driveId" },
  example: { driveId }, localItem: true, matchArgs: { "parentReference.driveId": "driveId" },
  fileEvidence: true, fields: { id: "driveItemId" }, consumes: { driveId: driveRule },
  produces: { field: "id", kind: "files.driveItem" } });
const path = "/drives/{drive-id}/items/{driveItem-id}";
const range = {
  ...base, op: "files.textRange", version: "beta", target: "drives", path: path + "/contentStream",
  operationId: "drives.GetItemsContentStream", documentation: "driveitem-get-contentstream",
  binary: "textRange", paging: "single", fields: { base64: "string", mediaType: "string", offset: "number", total: "number" },
  args: { driveId: "driveId", driveItemId: "driveItemId", offset: "integer", length: "integer" },
  ids: { "drive-id": "driveId", "driveItem-id": "driveItemId" }, example: { driveId, driveItemId, offset: 1, length: 4 },
  consumes: { driveId: driveRule, driveItemId: { kind: "files.driveItem", from: [children.operation.op], parents: ["driveId"] } },
} as const;
const direct = defineRead(range);
const download = defineRead({ ...range, op: "files.textDownload", version: "v1.0", binary: "textDownload",
  path: path + "/content", documentation: "driveitem-get-content", operationId: "drives.GetItemsContent" });
const docx = defineRead({ ...range, op: "files.document", binary: "docx", args: { driveId: "driveId", driveItemId: "driveItemId" },
  example: { driveId, driveItemId }, fields: { format: "string", source: "string", text: "string", truncated: "boolean" } });
const photo = defineRead({ ...base, op: "people.profile.image", paging: "single", binary: "photo", scope: "User.Read",
  path: "/me/photo/$value", documentation: "profilephoto-get", fields: { base64: "string", mediaType: "string" } });

function fixture(t: TestContext, reads = [drive, children, direct, download, docx, photo, ...meetingReads]) {
  const db = new DatabaseSync(":memory:");
  t.after(() => db.close());
  const saved = new Map<string, string>();
  const calls: Request[] = [];
  const responses: (() => Response)[] = [];
  const reader = new MailReader(() => ({
    async get(_, key) { return saved.get(key); },
    async put(_, value, _expires, check) {
      check();
      const key = String(saved.size + 1).padStart(43, "x");
      saved.set(key, value);
      return key;
    },
  }), { exec(query, ...params) { return db.prepare(query).all(...params); } }, reads);
  const grant: GraphGrant = {
    identity: { tid, oid: "subject" }, clientId: "app", lineage: "first", generation: 1,
    revision: 1, rev: "current", policyVersion: "v1", rights: reads.map(c => c.right),
    recheck() {},
    async dispatch(_, prepare) {
      const start = prepare("synthetic");
      this.recheck();
      const result = await start();
      this.recheck();
      return result;
    },
  };
  t.mock.method(globalThis, "fetch", async (req: Request) => {
    calls.push(req);
    return responses.shift()?.() ?? new Response(null, { status: 500 });
  });
  async function bind(item: unknown = file, driveType = "business") {
    responses.push(() => Response.json({ value: [{ id: driveId, name: "Drive", owner: { user: { id: grant.identity.oid } }, driveType }] }),
      () => Response.json({ value: [item] }));
    const selected = (await reader.read(grant, base.op, {})).items[0]?.id;
    const entry = (await reader.read(grant, children.operation.op, { driveId: selected })).items[0]?.id;
    return { driveId: selected, driveItemId: entry };
  }
  return { reader, grant, calls, responses, saved, bind };
}

const metadata = () => Response.json(file);
const partial = () => new Response("bcde", { status: 206, headers: { "Content-Range": "bytes 1-4/8" } });
const location = "https://abc-123.files.1drv.com/opaque-signed-ticket";
const redirect = () => Response.redirect(location, 302);

test("text ranges verify the complete interval and version on both sides of a single direct or redirected read", async t => {
  const { reader, grant, calls, responses, saved, bind } = fixture(t);
  const args = { ...await bind(), offset: 1, length: 4 };
  const expected = { items: [{ base64: "YmNkZQ==", mediaType: "text/plain", offset: 1, total: 8 }], complete: true };
  responses.push(metadata, partial, metadata, metadata, redirect, partial, metadata);
  assert.deepEqual(await reader.read(grant, range.op, args), expected);
  assert.deepEqual(await reader.read(grant, download.operation.op, args), expected);
  assert.equal(calls[3]?.url, "https://graph.microsoft.com/beta/drives/b!drive/items/item/contentStream");
  assert.equal(calls[3]?.headers.get("Range"), "bytes=1-4");
  assert.equal(calls[6]?.url, "https://graph.microsoft.com/v1.0/drives/b!drive/items/item/content");
  assert.equal(calls[6]?.headers.has("Range"), false);
  assert.equal(calls[7]?.url, location);
  assert.ok(calls[7]);
  assert.deepEqual([...calls[7].headers.keys()].sort(), ["accept", "accept-encoding", "range"]);
  for (const index of [3, 6, 7]) assert.equal(calls[index]?.headers.get("Accept-Encoding"), "identity");
  for (const call of calls) {
    assert.equal(call.redirect, "manual");
    assert.equal(call.headers.has("Authorization"), call.url !== location);
  }
  assert.doesNotMatch([...saved.values()].join(), /signed-ticket|notes.txt/);
  assert.throws(() => defineRead({ ...range, path: path + "/content" }));
  assert.throws(() => defineRead({ ...range, consumes: { driveId: driveRule } }));
});

test("range failures cannot trigger a fallback, disclose URLs, exceed a file or bypass authority", async t => {
  const { reader, grant, calls, responses, bind } = fixture(t);
  const args = { ...await bind(), offset: 1, length: 4 };
  for (const patch of [{ offset: -1 }, { offset: 5 }, { length: 8193 }, { length: 0 }, { driveItemId }, { range: "raw" }]) {
    await assert.rejects(reader.read(grant, range.op, { ...args, ...patch }), { code: "invalid_arguments" });
  }
  await assert.rejects(reader.read({ ...grant, rights: [drive.right, children.right, download.right] }, range.op, args),
    { code: "unavailable" });
  assert.equal(calls.length, 2);
  for (const bad of [redirect, () => new Response("abcdefgh"),
    () => new Response("bcde", { status: 206, headers: { "Content-Range": "bytes 1-4/9" } }),
    () => new Response("bad", { status: 206, headers: { "Content-Range": "bytes 1-4/8" } })]) {
    responses.push(metadata, bad);
    await assert.rejects(reader.read(grant, range.op, args), { code: "provider_error" });
    assert.equal(calls.at(-1)?.url.endsWith("/contentStream"), true);
  }
  for (const bad of [location + "?x", location + "#fragment", location + "/extra", location.replace("https", "http"),
    location.replace("abc", "extra.abc"), location.replace("abc", "user@abc"), location.replace(".com", ".com.invalid")]) {
    responses.push(metadata, () => new Response(null, { status: 302, headers: { location: bad } }));
    await assert.rejects(reader.read(grant, download.operation.op, args), { message: "provider_error" });
    assert.equal(calls.at(-1)?.url.endsWith("/content"), true);
  }
  responses.push(metadata, redirect, redirect);
  await assert.rejects(reader.read(grant, download.operation.op, args), { code: "provider_error" });
  assert.equal(calls.filter(call => call.url === location).length, 1);
  responses.push(metadata, partial, () => Response.json({ ...file, eTag: "moved" }));
  await assert.rejects(reader.read(grant, range.op, args), { code: "provider_error" });
});

test("Office content can only reach the exact document projection and never the raw text route", async t => {
  const { reader, grant, responses, calls, bind } = fixture(t);
  const bytes = createDocument("docx", "Synthetic paragraph");
  const item = { ...file, name: "notes.docx", file: { mimeType: documentMime.docx }, size: bytes.length };
  const args = await bind(item);
  await assert.rejects(reader.read(grant, range.op, { ...args, offset: 0, length: 4 }), { code: "invalid_arguments" });
  assert.equal(calls.length, 2);
  responses.push(() => Response.json(item), () => new Response(new Uint8Array(bytes),
    { headers: { "Content-Type": documentMime.docx } }), () => Response.json(item));
  assert.deepEqual((await reader.read(grant, docx.operation.op, args)).items,
    [{ format: "docx", text: "Synthetic paragraph", truncated: false, source: "body paragraphs" }]);
});

test("profile photos require an unredirected JPEG and never return partial data", async t => {
  const { reader, grant, responses, calls } = fixture(t);
  const jpg = (data: Uint8Array) => new Response(new Uint8Array(data), { headers: { "Content-Type": "image/jpg" } });
  const sample = photoBytes();
  responses.push(() => jpg(sample), () => jpg(Uint8Array.of(255, 216, 255, 217)), () => jpg(new Uint8Array(10_001)));
  assert.deepEqual((await reader.read(grant, photo.operation.op, {})).items,
    [{ base64: Buffer.from(sample).toString("base64"), mediaType: "image/jpeg" }]);
  assert.equal(calls[0]?.url, "https://graph.microsoft.com/v1.0/me/photo/$value");
  assert.equal(calls[0]?.headers.get("Accept-Encoding"), "identity");
  await assert.rejects(reader.read(grant, photo.operation.op, {}), { code: "provider_error" });
  await assert.rejects(reader.read(grant, photo.operation.op, {}), { code: "too_large" });
});

test("transcripts and notebook pages require separate source proofs and exact content types", async () => {
  const transcript = { ...base, op: "meetings.transcripts.content", target: "me", paging: "single", binary: "transcript",
    scope: "OnlineMeetingTranscript.Read.All", documentation: "calltranscript-get",
    path: "/me/onlineMeetings/{onlineMeeting-id}/transcripts/{callTranscript-id}/content", fields: { text: "string" },
    args: { meetingId: "id", transcriptId: "id" }, ids: { "onlineMeeting-id": "meetingId", "callTranscript-id": "transcriptId" },
    example: { meetingId: "meeting", transcriptId: "transcript" },
    consumes: { meetingId: { kind: "meetings.online", from: ["meetings.online.find"] },
      transcriptId: { kind: "meetings.transcript", from: ["meetings.transcripts.list"], parents: ["meetingId"] } } } as const;
  const notes = { ...base, op: "onenote.text", target: "me", paging: "single", binary: "noteText",
    scope: "Notes.Read", operationId: "me.onenote.GetPagesContent", documentation: "page-get", path: "/me/onenote/pages/{onenotePage-id}/content",
    fields: { text: "string" }, args: { pageId: "id" }, ids: { "onenotePage-id": "pageId" }, example: { pageId: "page" },
    consumes: { pageId: { kind: "onenote.page", from: ["onenote.pages"], global: true } } } as const;
  assert.throws(() => defineRead({ ...transcript, consumes: undefined }));
  assert.throws(() => defineRead({ ...transcript, scope: "CallTranscripts.Read.All" }));
  assert.throws(() => defineRead({ ...notes, path: "/me/onenote/resources/{onenotePage-id}/content" }));
  const shared = { ...notes, op: "onenote.sharedText", scope: "Notes.Read.All",
    consumes: { pageId: { kind: "onenote.sharedPage", from: ["onenote.sharedPages"], global: true } } } as const;
  assert.deepEqual(defineRead(shared).right.requiresAny, [["onenote.sharedPages"]]);
  for (const spec of [
    { ...shared, scope: notes.scope }, { ...shared, consumes: notes.consumes }, { ...notes, consumes: shared.consumes },
    { ...shared, op: notes.op }, { ...shared, operationId: "other" },
    { ...shared, consumes: { pageId: { ...shared.consumes.pageId, from: ["onenote.pages", "onenote.sharedPages"] } } },
    { ...shared, consumes: { pageId: { ...shared.consumes.pageId, global: undefined } } },
  ]) assert.throws(() => defineRead(spec));
  const parse = (spec: typeof notes | typeof shared | typeof transcript, response: Response) => {
    const step = defineRead(spec).plan(spec.example);
    return readMedia(spec.binary, step.url, tid, spec.example, undefined, async () => assert.fail(), call => {
      assert.equal(call.url.includes("?"), false);
      assert.equal(call.accept, spec.binary === "transcript" ? "text/vtt" : "text/html");
      return call.parse(response, new AbortController().signal, () => {});
    });
  };
  const vtt = "WEBVTT\n\n00:00:00.000 --> 00:00:01.000\n<v Speaker>Words";
  assert.deepEqual(await parse(transcript, streamed([vtt], { "Content-Type": "text/vtt" })), { text: vtt });
  await assert.rejects(parse(transcript, streamed([vtt])), { code: "provider_error" });
  await assert.rejects(parse(transcript, new Response("denied", { status: 403 })), { code: "unavailable" });
  for (const page of [notes, shared]) assert.deepEqual(await parse(page, streamed(["<html><body>Page<img src='https://example.invalid'/></body></html>"],
    { "Content-Type": "text/html" })), { text: "Page" });
});

test("the transcript reader preserves all 12,000 UTF-8 bytes and fails closed above the wire or page budget", async t => {
  const { reader, grant, calls, responses } = fixture(t);
  const joinMeetingId = "123456789";
  const meeting = { id: "meeting", subject: null, startDateTime: null, endDateTime: null, allowedPresenters: null,
    allowRecording: null, allowTranscription: null, recordAutomatically: null, joinMeetingIdSettings: { joinMeetingId } };
  const header = "WEBVTT\n\n";
  const vtt = (chunk: string) => () => streamed([header, chunk], { "Content-Type": "text/vtt" });
  const exact = "a".repeat(11_992);
  const unicode = "é".repeat(5996);
  responses.push(() => Response.json({ value: [meeting] }),
    () => Response.json({ value: [{ id: "transcript", createdDateTime: null, endDateTime: null }] }),
    vtt(exact), vtt(unicode), vtt(unicode + "a"), vtt("\n".repeat(11_992)),
    () => streamed([header, exact], { "Content-Type": "text/vtt", "Content-Encoding": "gzip" }));
  const meetingId = (await reader.read(grant, "meetings.online.find", { joinMeetingId })).items[0]?.id;
  const transcriptId = (await reader.read(grant, "meetings.transcripts.list", { meetingId })).items[0]?.id;
  const read = () => reader.read(grant, "meetings.transcripts.content", { meetingId, transcriptId });
  for (const text of [exact, unicode]) {
    assert.equal(Buffer.byteLength(header + text), 12_000);
    assert.deepEqual(await read(), { complete: true, items: [{ text: header + text }] });
  }
  await assert.rejects(read(), { code: "too_large" });
  await assert.rejects(read(), { code: "too_large" });
  await assert.rejects(read(), { code: "provider_error" });
  assert.equal(calls.length, 7);
  for (const req of calls.slice(2)) assert.equal(req.headers.get("Accept-Encoding"), "identity");
});

function photoBytes() {
  // Three 8x8 constant components. Each block has one zero DC code and one EOB.
  return Uint8Array.of(
    0xff, 0xd8,
    0xff, 0xe0, 0, 16, 74, 70, 73, 70, 0, 1, 1, 0, 0, 1, 0, 1, 0, 0,
    0xff, 0xdb, 0, 67, 0, ...Array<number>(64).fill(1),
    0xff, 0xc0, 0, 17, 8, 0, 8, 0, 8, 3, 1, 0x11, 0, 2, 0x11, 0, 3, 0x11, 0,
    0xff, 0xc4, 0, 38, 0, 1, ...Array<number>(16).fill(0), 0x10, 1, ...Array<number>(16).fill(0),
    0xff, 0xda, 0, 12, 3, 1, 0, 2, 0, 3, 0, 0, 63, 0, 3, 0xff, 0xd9,
  );
}

test("photo structure requires one bounded baseline frame, declared tables, a scan and exact end", () => {
  const sample = photoBytes();
  validateJpeg(sample);
  const deny = (bytes: Uint8Array) => assert.throws(() => validateJpeg(bytes), { code: "provider_error" });
  for (let n = 0; n < sample.length; n++) deny(sample.slice(0, n));
  deny(Uint8Array.of(0xff, 0xd8, 0xff, 0xd9));
  deny(Uint8Array.of(...sample, 0));
  deny(Uint8Array.of(...sample, ...sample));
  deny(Uint8Array.of(...sample.slice(0, -3), 0xff, 0xd9));
  deny(Uint8Array.of(...sample.slice(0, -2), 0xff, 0xd0, 0xff, 0xd9));
  for (const marker of [0xe0, 0xe1, 0xe2, 0xed, 0xfe]) {
    deny(Uint8Array.of(0xff, 0xd8, 0xff, marker, 0, 5, 1, 2, 3, ...sample.slice(2)));
  }
  const frame = sample.indexOf(0xc0);
  const table = sample.indexOf(0xc4);
  const scan = sample.indexOf(0xda);
  for (const [offset, value] of [
    [5, 255], [19, 1], [24, 16], [25, 0], [frame, 0xc2], [frame + 3, 12],
    [frame + 5, 0], [frame + 6, 5], [frame + 7, 250], [frame + 8, 4], [frame + 10, 0],
    [frame + 11, 3], [table + 4, 2], [table + 20, 255], [scan + 3, 0], [scan + 5, 0x11],
    [scan + 6, 1], [scan + 11, 64], [scan + 12, 1],
  ] as const) {
    const changed = sample.slice();
    changed[offset] = value;
    deny(changed);
  }
});

const rootPath = "/drives/" + driveId + "/root:";
const rootParent = { driveId, id: "rootId", path: rootPath, siteId, driveType: "business" };
const pinned = { ...file, parentReference: rootParent };
const realFiles = [listDrives, rootChildren, itemChildren, textRange];

test("a business root listing seals a bare site GUID only for exact by-ID checks before and after content", async t => {
  const { reader, grant, calls, responses, saved, bind } = fixture(t, realFiles);
  assert.equal(fileEvidence(pinned, tid), undefined);
  const args = { ...await bind(pinned), offset: 1, length: 4 };
  const current = () => Response.json(pinned);
  responses.push(current, partial, current);
  assert.equal((await reader.read(grant, range.op, args)).items[0]?.base64, "YmNkZQ==");
  assert.deepEqual(calls.map(call => new URL(call.url).pathname), [
    "/v1.0/me/drives", "/v1.0/drives/b!drive/root/children", "/v1.0/drives/b!drive/items/item",
    "/beta/drives/b!drive/items/item/contentStream", "/v1.0/drives/b!drive/items/item",
  ]);
  for (const i of [1, 2, 4]) {
    const select = new URL(calls[i]!.url).searchParams.get("$select")?.split(",");
    for (const field of ["parentReference", "sharepointIds", "shared", "remoteItem", "pendingOperations"]) {
      assert.ok(select?.includes(field));
    }
  }
  assert.doesNotMatch([...saved.values()].join(), /root:|notes\.txt|version|00000000-0000/);
  for (const patch of [{ id: "other" }, { shared: {} }, { eTag: "other" }, { "@odata.deltaLink": "other" },
    ...["webId", "siteId", "listId", "tenantId"].map(key => ({ sharepointIds: { ...file.sharepointIds, [key]: key === "siteId" ? webId : siteId } })),
    ...[{ id: "other" }, { siteId: null }, { driveId: "b!other" }, { path: rootPath + "/Moved" },
      { driveType: "personal" }, { shareId: "alias" }].map(parent => ({ parentReference: { ...rootParent, ...parent } }))]) {
    const altered = () => Response.json({ ...pinned, ...patch });
    const before = calls.length;
    responses.push(altered, current, partial, altered);
    await assert.rejects(reader.read(grant, range.op, args), { code: "provider_error" });
    assert.equal(calls.length, before + 1);
    await assert.rejects(reader.read(grant, range.op, args), { code: "provider_error" });
    assert.equal(calls.length, before + 4);
  }
  const before = calls.length;
  await assert.rejects(reader.read({ ...grant, rights: [listDrives.right, textRange.right] }, range.op, args), { code: "unavailable" });
  assert.equal(calls.length, before);
});

test("unverified root selectors and mixed items never receive bare-GUID content evidence", async t => {
  const { reader, grant, calls, bind } = fixture(t, realFiles);
  for (const item of [pinned, { ...pinned, shared: {} }, { ...pinned, deleted: {} }, { ...pinned, bundle: {} },
    { ...pinned, sharepointIds: { ...file.sharepointIds, listId: undefined } },
    ...[{ siteId: listId }, { id: "../other" }, { id: file.id }, { shareId: "alias" }, { driveType: "personal" },
      ...[undefined, "/drive/root:", rootPath + "/", rootPath + "/Moved", "/drives/b!other/root:"].map(path => ({ path }))]
      .map(parent => ({ ...pinned, parentReference: { ...rootParent, ...parent } }))]) {
    const args = { ...await bind(item, item === pinned ? "personal" : "business"), offset: 1, length: 4 };
    const before = calls.length;
    await assert.rejects(reader.read(grant, range.op, args), { code: "invalid_arguments" });
    assert.equal(calls.length, before);
  }
});

test("nested bare site IDs require a sealed local folder in the same drive, path and SharePoint realm", async t => {
  const { reader, grant, calls, responses, bind, saved } = fixture(t, realFiles);
  const folder = { id: "folder", name: "My folder", size: 0, folder: {}, parentReference: rootParent, sharepointIds: file.sharepointIds };
  const parent = { ...rootParent, id: folder.id, path: rootPath + "/My%20folder" };
  const nested = { ...pinned, parentReference: parent };
  async function child(args: Awaited<ReturnType<typeof bind>>, item: unknown) {
    responses.push(() => Response.json({ value: [item] }));
    const result = await reader.read(grant, itemChildren.operation.op, args);
    return { ...args, driveItemId: result.items[0]?.id, offset: 1, length: 4 };
  }
  const selected = await bind(folder);
  const token = await child(selected, nested);
  responses.push(() => Response.json(nested), partial, () => Response.json(nested));
  assert.equal((await reader.read(grant, range.op, token)).items[0]?.base64, "YmNkZQ==");
  assert.doesNotMatch([...saved.values()].join(), /My folder|My%20folder/);
  await assert.rejects(child(selected, pinned), { code: "provider_error" });
  for (const args of [await child(await bind({ ...folder, shared: {} }), nested),
    await child(selected, { ...nested, sharepointIds: { ...file.sharepointIds, listId: webId } }),
    await child(selected, { ...nested, parentReference: { ...parent, path: rootPath + "/Other" } }),
    await child(selected, { ...nested, parentReference: { ...parent, path: rootPath + "/%2E%2E" } })]) {
    const before = calls.length;
    await assert.rejects(reader.read(grant, range.op, args), { code: "invalid_arguments" });
    assert.equal(calls.length, before);
  }
});
