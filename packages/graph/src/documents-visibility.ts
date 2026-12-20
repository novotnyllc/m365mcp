import type { SaxesTagNS } from "saxes";
import { requirePart } from "./documents-archive.ts";
import { attribute, sheet, slides, walk, word } from "./documents-parts.ts";

function flag(value: string | undefined, fallback = false) {
  if (value === undefined) return fallback;
  if (["1", "true", "on"].includes(value)) return true;
  requirePart(["0", "false", "off"].includes(value));
  return false;
}

// Use stable SAX offsets, not names or shape IDs. Collect flags before reading
// text so a late property cannot expose an earlier run, even in unordered XML.
export function hiddenContent(xml: string, docx: boolean) {
  const hidden = new Set<number>();
  let hiddenSlide = false;
  walk(xml, ({ tag }, parents) => {
    if (docx) {
      if (tag.uri !== word || !["vanish", "webHidden", "specVanish"].includes(tag.local)) return;
      const val = Object.values(tag.attributes).find(a => a.uri === word && a.local === "val");
      if (!flag(val?.value, true)) return;
      const run = parents.findLast(p => p.tag.uri === word && p.tag.local === "r");
      requirePart(run);
      hidden.add(run.begin);
    } else if (tag.uri === slides) {
      if (!parents.length) hiddenSlide = !flag(tag.attributes.show?.value, true);
      if (tag.local !== "cNvPr" || !flag(tag.attributes.hidden?.value)) return;
      const shape = parents.findLast(p => p.tag.uri === slides &&
        ["sp", "grpSp", "cxnSp", "graphicFrame", "pic", "spTree"].includes(p.tag.local));
      requirePart(shape);
      hidden.add(shape.begin);
    }
  });
  return { hidden, hiddenSlide };
}

function zero(value: string | undefined) {
  if (value === undefined) return false;
  requirePart(value.length <= 32 && /^(?:\d+\.?\d*|\.\d+)$/.test(value));
  return Number(value) === 0;
}

export function hiddenRow(tag: SaxesTagNS) {
  return flag(tag.attributes.hidden?.value) || zero(tag.attributes.ht?.value);
}

// Difference array makes overlapping ranges linear in XML size plus Excel's
// fixed column count. A visible override cannot undo a hidden range.
export function hiddenColumns(xml: string) {
  const ranges = new Int32Array(16_386);
  walk(xml, ({ tag }, parents) => {
    if (tag.uri !== sheet) return;
    if (tag.local === "sheetFormatPr") {
      requirePart(!flag(tag.attributes.zeroHeight?.value) && !zero(tag.attributes.defaultRowHeight?.value) &&
        !zero(tag.attributes.defaultColWidth?.value));
    }
    if (tag.local !== "col") return;
    requirePart(parents.length === 2 && parents[1]?.tag.uri === sheet && parents[1].tag.local === "cols");
    const min = attribute(tag, "min"), max = attribute(tag, "max");
    requirePart(/^[1-9]\d{0,4}$/.test(min) && /^[1-9]\d{0,4}$/.test(max) &&
      Number(min) <= Number(max) && Number(max) <= 16_384);
    if (!flag(tag.attributes.hidden?.value) && !zero(tag.attributes.width?.value)) return;
    ranges[Number(min)] = (ranges[Number(min)] ?? 0) + 1;
    ranges[Number(max) + 1] = (ranges[Number(max) + 1] ?? 0) - 1;
  });
  let active = 0;
  for (let i = 1; i <= 16_384; i++) {
    active += ranges[i] ?? 0;
    ranges[i] = active;
  }
  return (letters: string) => {
    let index = 0;
    for (const letter of letters) index = index * 26 + letter.charCodeAt(0) - 64;
    return ranges[index] !== 0;
  };
}
