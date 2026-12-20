import assert from "node:assert/strict";

// The caller must supply a reviewed complete statement from the same pinned
// archive. Neither an SDK import nor an unrelated sample is a selector proof.
export function assertSdkCall(pageBody: string, samplePath: string, sampleBody: string, statement: string) {
  assert(/^includes\/snippets\/csharp\/[a-zA-Z0-9_-]+-csharp-snippets\.md$/.test(samplePath));
  const include = "[!INCLUDE [sample-code](../" + samplePath + ")]";
  assert(pageBody.split(/\r?\n/).includes(include), "missing SDK include " + samplePath);
  assert(/^(?:var result = )?await graphClient\./.test(statement));
  assert.deepEqual(sampleBody.split(/\r?\n/).filter(line => line.includes("await graphClient.")), [statement]);
}
