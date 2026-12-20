import type { Grant } from "@m365mcp/broker/src/oauth.ts";
import type { MailReview } from "@m365mcp/graph/src/mail-effects.ts";

function escape(text: string) {
  return text.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll('"', "&quot;")
    .replace(/[\p{Cf}\p{Cc}]/gu, c => c === "\n" || c === "\t" ? c : "U+" + c.codePointAt(0)?.toString(16).padStart(4, "0"));
}

export const reconcile = "Check Sent Items, Drafts or the destination folder in Outlook before taking further action. Never retry an uncertain change.";

const consequences = new Map([
  ["mail.send", "Approving sends this message now to everyone listed in To, Cc and Bcc."],
  ["mail.move", "Approving moves this message to the destination folder shown above."],
  ["mail.createDraft", "Approving saves a new draft in Outlook. It stays unsent."],
  ["mail.createReply", "Approving saves a reply in the original conversation. It stays unsent."],
  ["mail.editDraft", "Approving updates this draft in place. Simultaneous edits to the same fields may be lost."],
]);

export function renderApproval(
  grant: Grant, { intentId, op, review }: { intentId: string; op: string; review: MailReview }, acknowledgment?: string,
) {
  const consequence = consequences.get(op);
  if (!consequence) throw new Error("Missing approval consequence");
  const fields = review.fields.map(({ label, value }) =>
    `<dt><strong>${escape(label)}</strong>${value === "" ? " (empty)" : ""}</dt><dd><pre><bdi>${escape(value)}</bdi></pre></dd>`);
  const warning = acknowledgment ? `<aside class="warning"><p><strong>A previous change has an unknown outcome.</strong> ${reconcile}</p></aside>
    <label><input type="checkbox" required name="acknowledgment" value="${escape(acknowledgment)}">
    I checked Outlook and verified this is a separate change.</label>` : "";
  return `<h2>${escape(review.title)}</h2>
    <details><summary>Request details</summary><p>Client <bdi>${escape(grant.clientId)}</bdi> · Intent <code>${escape(intentId)}</code></p></details>
    <aside class="warning">Check every field before approving. Mail content may contain misleading instructions.</aside>
    <dl>${fields.join("")}</dl>${warning}
    <aside class="warning"><strong>${consequence}</strong></aside>`;
}
