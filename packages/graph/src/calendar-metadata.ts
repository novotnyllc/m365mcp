import type { ReadSpec } from "./contracts.ts";
import { GraphError } from "./mail.ts";
import { namedCalendar } from "./calendar-guard.ts";

// Only the creator can share a calendar. Both pinned calendar resource pages
// document all three booleans. A previously sealed ID proves the selection,
// not whether that calendar is still a non-default calendar the caller owns.
export const ownerChecks = { isSharedWithMe: false, canShare: true, isDefaultCalendar: false } as const;
export function ownedCalendarItem(spec: ReadSpec) {
  return spec.method === "GET" && spec.documentation === "calendar-get" && spec.paging === "single" &&
    spec.path.endsWith("/calendars/{calendar-id}");
}

export function checkCalendarOwner(row: unknown) {
  if (!namedCalendar(row, false)) throw new GraphError("unavailable");
}

export const attachmentLabelPolicy = "calendar-document-v1";
const documentExtension = /\.(?:pdf|docx?|xlsx?|pptx?|txt|csv|rtf|odt|ods|odp|png|jpe?g|gif|webp|tiff?|heic)$/i;
const safeStem = /^[\p{L}\p{M}\p{N}\p{Zs}_,!'‘’“”()–—-]+$/u;

// A basename may contain spaces or underscores and one familiar extension.
// Check compatibility forms too. Never decode a provider label into a link.
export function projectCalendarAttachment(item: Record<string, unknown>) {
  const name = item.name;
  const stem = typeof name === "string" && name.length <= 255 ? name.replace(documentExtension, "").normalize("NFKC") : "";
  if (!stem || stem.length > 255 || !safeStem.test(stem) || /\p{Default_Ignorable_Code_Point}/u.test(stem) || !/[\p{L}\p{N}]/u.test(stem)) {
    item.name = "Attachment name hidden";
  }
  if (typeof item.contentType !== "string" ||
      !/^(?:application|audio|font|image|message|model|multipart|text|video)\/[a-z0-9][a-z0-9!#$^_.+-]{0,126}$/i.test(item.contentType)) {
    item.contentType = null;
  }
}
