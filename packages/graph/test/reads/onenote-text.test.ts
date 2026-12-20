import assert from "node:assert/strict";
import test from "node:test";
import { extractNoteText } from "../../src/reads/onenote-text.ts";

const wrap = (body: string) => "<html><head><title>hidden</title></head><body>" + body + "</body></html>";

test("OneNote text comes only from allowed page body nodes", () => {
  assert.equal(extractNoteText(wrap(`
    <div style="position:absolute; left:48px; top:90px; width:500px">
      <h1 lang="en">A &amp; B</h1>
      <p style="font-family:Calibri;font-size:11pt"><b>Hello</b> <span>世界</span><br />Next</p>
      <a href="https://example.test/">hidden</a><img alt="hidden" src="https://example.test/">
      <object data="hidden"><p>hidden</p></object><iframe src="hidden">hidden</iframe>
      <script>hidden</script><template>hidden</template><svg><text>hidden</text></svg>
      <table><tr><td data-id="hidden">one</td><td>two</td></tr></table>
      <!-- hidden --><p onclick="hidden">End</p>
    </div>`)), "A & B\nHello 世界\nNext\none\ntwo\nEnd");
});

test("hidden text, CSS, decoded markup and URLs cannot survive the OneNote text boundary", () => {
  for (const item of [
    "<div hidden>secret</div>", "<p aria-hidden='true'>secret</p>", "<style>p {display:none}</style>",
    "<p style='display:none'>secret</p>", "<div style='color:white'>secret</div>",
    "<span style='background:url(https://example.test)'>secret</span>", "<link rel=stylesheet href='hidden'>",
    "&lt;script&gt;", "https&#58;//example.test", "java<b>script:</b>secret", "www.example.test",
    "&#x202e;secret", "&#x200b;secret", "\u0000", "<p>unclosed", "<p id=a id=b>duplicate</p>",
  ]) assert.throws(() => extractNoteText(wrap("Start" + item)), { code: "provider_error" }, item);
  for (const html of ["plain text", "<div>fragment</div>", "<body>unfinished", wrap("<img src=x>")]) {
    assert.throws(() => extractNoteText(html), { code: "provider_error" });
  }
});

test("OneNote extraction bounds bytes, tags, depth and output independently", () => {
  assert.equal(extractNoteText(wrap("a".repeat(4096))).length, 4096);
  for (const body of ["x".repeat(4097), "あ".repeat(22_000), "<br>".repeat(2050),
    "<div>".repeat(64) + "x" + "</div>".repeat(64)]) {
    assert.throws(() => extractNoteText(wrap(body)), { code: "too_large" });
  }
});
