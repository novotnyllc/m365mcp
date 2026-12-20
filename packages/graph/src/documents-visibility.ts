import type { SaxesTagNS } from "saxes";
import { requirePart } from "./documents-archive.ts";
import { attribute, hiddenWordProperty, sheet, slides, walk, word } from "./documents-parts.ts";

function flag(value: string | undefined, fallback = false) {
  if (value === undefined) return fallback;
  if (["1", "true", "on"].includes(value)) return true;
  requirePart(["0", "false", "off"].includes(value));
  return false;
}

const nonVisual = new Map([
  ["sp", "nvSpPr"], ["grpSp", "nvGrpSpPr"], ["cxnSp", "nvCxnSpPr"],
  ["graphicFrame", "nvGraphicFramePr"], ["pic", "nvPicPr"], ["spTree", "nvGrpSpPr"],
]);

// Use stable SAX offsets, not names or shape IDs. Collect flags before reading
// text so a late property cannot expose an earlier run, even in unordered XML.
export function hiddenContent(xml: string, docx: boolean) {
  const hidden = new Set<number>();
  let hiddenSlide = false;
  walk(xml, ({ tag }, parents) => {
    if (!docx && !parents.length) {
      requirePart(tag.uri === slides && tag.local === "sld");
      hiddenSlide = !flag(tag.attributes.show?.value, true);
    }
    if (docx && hiddenWordProperty(tag)) {
      const run = parents.at(-2);
      const properties = parents.at(-1)?.tag;
      requirePart(run?.tag.uri === word && run.tag.local === "r" &&
        properties?.uri === word && properties.local === "rPr");
      hidden.add(run.begin);
    }

    // A locked canvas or extension may carry its own hidden shapes. Only
    // suppress text when the exact PowerPoint owner is known. Otherwise fail
    // closed, including a hidden drawing surrounding Word text.
    if (!Object.values(tag.attributes).some(attr => attr.local === "hidden" && flag(attr.value))) return;
    const shape = parents.at(-2);
    const properties = parents.at(-1)?.tag;
    requirePart(!docx && tag.uri === slides && tag.local === "cNvPr" && shape && properties &&
      parents.every(p => p.tag.uri === slides) &&
      parents[0]?.tag.local === "sld" && parents[1]?.tag.local === "cSld" && parents[2]?.tag.local === "spTree" &&
      (shape.tag.local === "spTree" ? parents.length === 4 : parents.length >= 5) &&
      parents.slice(3, -2).every(p => p.tag.local === "grpSp") && nonVisual.get(shape.tag.local) === properties.local);
    hidden.add(shape.begin);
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
    if (tag.local !== "sheetFormatPr" && tag.local !== "col") return;
    requirePart(parents[0]?.tag.uri === sheet && parents[0].tag.local === "worksheet");
    if (tag.local === "sheetFormatPr") {
      requirePart(parents.length === 1 && !flag(tag.attributes.zeroHeight?.value) && !zero(tag.attributes.defaultRowHeight?.value) &&
        !zero(tag.attributes.defaultColWidth?.value));
      return;
    }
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
