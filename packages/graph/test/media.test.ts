import assert from "node:assert/strict";
import test from "node:test";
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
