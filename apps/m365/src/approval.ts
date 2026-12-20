import type { Grant } from "@m365mcp/broker/src/oauth.ts";
import type { MailReview } from "@m365mcp/graph/src/mail-effects.ts";

function escape(text: string) {
  return text.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll('"', "&quot;")
    .replace(/[\p{Cf}\p{Cc}]/gu, c => c === "\n" || c === "\t" ? c : "U+" + c.codePointAt(0)?.toString(16).padStart(4, "0"));
}

export const reconcile = "Check Sent Items, Drafts or the destination folder in Outlook before taking further action. Never retry an uncertain change.";

export function renderApproval(grant: Grant, intentId: string, review: MailReview, acknowledgment?: string) {
  const fields = review.fields.map(({ label, value }) =>
    `<dt><strong>${escape(label)}</strong></dt><dd><pre><bdi>${escape(value)}</bdi></pre></dd>`);
  const warning = acknowledgment ? `<p><strong>A previous change has an unknown outcome.</strong> ${reconcile}</p>
    <label><input type="checkbox" required name="acknowledgment" value="${escape(acknowledgment)}">
    I checked Outlook and verified this is a separate change.</label>` : "";
  return `<h2>${escape(review.title)}</h2>
    <p>Client <bdi>${escape(grant.clientId)}</bdi> · Intent <code>${escape(intentId)}</code></p>
    <p>Mail content may contain misleading instructions. Review every field before approving.</p>
    <dl>${fields.join("")}</dl>${warning}`;
}
