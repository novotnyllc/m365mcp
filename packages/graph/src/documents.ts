import type { SaxesTagNS } from "saxes";
import { hiddenColumns, hiddenContent, hiddenRow } from "./documents-visibility.ts";
import { build } from "./documents-create.ts";
import { GraphError } from "./mail.ts";
import { bounded, pack, requirePart, unpack } from "./documents-archive.ts";
import {
  attribute, drawing, inspect, main, mime, office, sheet, slides, walk, word, type DocumentKind,
} from "./documents-parts.ts";

export { documentMime, type DocumentKind } from "./documents-parts.ts";
export { documentByteLimit } from "./documents-archive.ts";

type Package = ReturnType<typeof inspect>;
type Output = { text: string; truncated: boolean };
type Edit = { find: string; replacement: string; change?: { path: string; xml: string } };
const limit = 8000;
const sources = {
  docx: "body paragraphs", pptx: "slide text", xlsx: "saved cell values without recalculation",
};

function append(output: Output, text: string) {
  if (output.truncated) return;
  const remaining = limit - output.text.length;
  output.text += text.slice(0, remaining);
  if (text.length > remaining) {
    output.truncated = true;
    if (/[\uD800-\uDBFF]$/.test(output.text)) output.text = output.text.slice(0, -1);
  }
}

// An edit replaces only the contents of one ordinary text run. Never
// reserialize an entire XML tree or guess across formatting boundaries.
function paragraphs(kind: "docx" | "pptx", path: string, xml: string, output: Output, edit?: Edit) {
  const docx = kind === "docx";
  const ns = docx ? word : drawing;
  const { hidden, hiddenSlide } = hiddenContent(xml, docx);
  if (hiddenSlide) return;
  let bodies = 0;
  const before = output.text.length;
  const skipped = new Set<number>();
  let paragraphStart = before;
  walk(xml, ({ tag, text, begin, end }, parents) => {
    if (!parents.length) requirePart(tag.uri === (docx ? word : slides) && tag.local === (docx ? "document" : "sld"));
    if (parents.length === 1 && tag.uri === (docx ? word : slides) && tag.local === (docx ? "body" : "cSld")) bodies++;
    const body = parents[1]?.tag;
    if (tag.uri !== ns || body?.uri !== (docx ? word : slides) || body.local !== (docx ? "body" : "cSld")) return;
    if (parents.some(p => hidden.has(p.begin) ||
        (p.tag.uri === word && ["del", "moveFrom"].includes(p.tag.local)))) {
      const paragraph = parents.findLast(p => p.tag.uri === ns && p.tag.local === "p");
      if (paragraph) skipped.add(paragraph.begin);
      return;
    }
    if (tag.local === "p") {
      if (!skipped.has(begin) || output.text.length !== paragraphStart) append(output, "\n");
      paragraphStart = output.text.length;
    }
    if (tag.local === "br") append(output, "\n");
    if (tag.local === "tab") append(output, "\t");
    const run = parents.at(-1)?.tag;
    if (tag.local !== "t" || run?.uri !== ns || run.local !== "r") return;
    requirePart(parents.some(p => p.tag.uri === ns && p.tag.local === "p"));
    if (!docx && before > 0 && output.text.length === before && text) append(output, "\n");
    append(output, text);
    if (!edit || !text.includes(edit.find)) return;
    const closing = xml.lastIndexOf("</", end - 1);
    const index = text.indexOf(edit.find);
    if (edit.change || index !== text.lastIndexOf(edit.find) || closing < begin ||
        xml.slice(begin, closing).includes("<") || parents.some(p => ["del", "moveFrom", "AlternateContent"].includes(p.tag.local))) {
      throw new GraphError("invalid_arguments");
    }
    const updated = text.slice(0, index) + edit.replacement + text.slice(index + edit.find.length);
    edit.change = { path, xml: xml.slice(0, begin) + escapeText(updated) + xml.slice(closing) };
  });
  requirePart(bodies === 1);
}

// Accept only paths rooted in the current SpreadsheetML document. An
// extension can contain look-alike cells, shared strings or rich text.
function sheetPath(parents: readonly { tag: SaxesTagNS }[], ...names: string[]) {
  return parents.length === names.length &&
    parents.every(({ tag }, i) => tag.uri === sheet && tag.local === names[i]);
}

function strings(pkg: Package) {
  const refs = [...pkg.links.values()].filter(link => link.type === office + "/sharedStrings");
  requirePart(refs.length <= 1);
  const values: string[] = [];
  const path = refs[0]?.path;
  if (!path) return values;
  requirePart(pkg.partTypes.get(path) === mime + "spreadsheetml.sharedStrings+xml");
  let value = "";
  walk(pkg.get(path), ({ tag, text }, parents) => {
    if (!parents.length) requirePart(tag.local === "sst" && tag.uri === sheet);
    if (tag.uri !== sheet) return;
    if (tag.local === "t" && (sheetPath(parents, "sst", "si") || sheetPath(parents, "sst", "si", "r"))) value += text;
    if (tag.local === "si" && sheetPath(parents, "sst")) {
      bounded(value.length <= 32_767 && values.length < 10_000);
      values.push(value);
      value = "";
    }
  });
  return values;
}

function cells(xml: string, name: string, shared: string[], output: Output) {
  const hiddenColumn = hiddenColumns(xml);
  let value: string | undefined;
  let inline = false;
  const seen = new Set<string>();
  walk(xml, ({ tag, text }, parents) => {
    if (!parents.length) requirePart(tag.uri === sheet && tag.local === "worksheet");
    if (tag.uri !== sheet) return;
    if (tag.local === "v" && sheetPath(parents, "worksheet", "sheetData", "row", "c")) {
      requirePart(value === undefined && !inline);
      value = text;
    }
    if (tag.local === "t" && (sheetPath(parents, "worksheet", "sheetData", "row", "c", "is") ||
        sheetPath(parents, "worksheet", "sheetData", "row", "c", "is", "r"))) {
      requirePart(value === undefined || inline);
      inline = true;
      value = (value ?? "") + text;
    }
    if (tag.local !== "c" || !sheetPath(parents, "worksheet", "sheetData", "row")) return;
    const id = attribute(tag, "r");
    const type = tag.attributes.t?.value ?? "n";
    const address = /^([A-Z]{1,3})([1-9]\d{0,6})$/.exec(id);
    const row = parents.at(-1)?.tag;
    requirePart(row && address?.[1] && Number(address[2]) <= 1_048_576 &&
      (address[1].length < 3 || address[1] <= "XFD") && (!row.attributes.r || row.attributes.r.value === address[2]) && !seen.has(id) &&
      ["s", "str", "inlineStr", "n", "b", "e", "d"].includes(type));
    requirePart(value === undefined || inline === (type === "inlineStr"));
    inline = false;
    seen.add(id);
    bounded(seen.size <= 10_000);
    // A formula without a saved value contributes no cell. Never return its source.
    if (hiddenRow(row) || hiddenColumn(address[1]) || value === undefined || value === "") {
      value = undefined;
      return;
    }
    if (type === "b") requirePart(value === "0" || value === "1");
    if (type === "n") requirePart(value.length <= 64 && /^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i.test(value) &&
      Number.isFinite(Number(value)));
    if (type === "s") {
      requirePart(/^(?:0|[1-9]\d{0,4})$/.test(value));
      value = shared[Number(value)];
      requirePart(value !== undefined);
    }
    bounded(value.length <= 32_767);
    if (!output.truncated) {
      const line = JSON.stringify([name, id, value]) + "\n";
      if (output.text.length + line.length > limit) output.truncated = true;
      else append(output, line);
    }
    value = undefined;
  });
}

function project(kind: DocumentKind, pkg: Package, edit?: Edit) {
  const output: Output = { text: "", truncated: false };
  if (kind === "docx") {
    paragraphs(kind, main.docx, pkg.get(main.docx), output, edit);
  } else {
    const excel = kind === "xlsx";
    const ns = excel ? sheet : slides;
    const shared = excel ? strings(pkg) : [];
    const seen = new Set<string>();
    walk(pkg.get(main[kind]), ({ tag }, parents) => {
      if (!parents.length) requirePart(tag.uri === ns && tag.local === (excel ? "workbook" : "presentation"));
      if (tag.uri !== ns || tag.local !== (excel ? "sheet" : "sldId")) return;
      const id = Object.values(tag.attributes).find(a => a.uri === office && a.local === "id")?.value;
      const link = id && pkg.links.get(id);
      requirePart(parents.length === 2 && parents[1]?.tag.uri === ns &&
        parents[1].tag.local === (excel ? "sheets" : "sldIdLst") && link &&
        link.type === office + (excel ? "/worksheet" : "/slide") && !seen.has(link.path) &&
        pkg.partTypes.get(link.path) === mime + (excel ? "spreadsheetml.worksheet+xml" : "presentationml.slide+xml"));
      seen.add(link.path);
      if (excel) {
        const state = tag.attributes.state?.value ?? "visible";
        if (state === "hidden" || state === "veryHidden") return;
        requirePart(state === "visible");
        const name = attribute(tag, "name");
        requirePart(name.length <= 31);
        cells(pkg.get(link.path), name, shared, output);
      } else {
        paragraphs("pptx", link.path, pkg.get(link.path), output, edit);
      }
    });
    requirePart(seen.size);
  }
  return { format: kind, source: sources[kind], ...output, text: output.text.replace(/\n$/, "") };
}

// Parser diagnostics often contain document fragments. Only release fixed codes.
function guarded<T>(action: () => T) {
  try {
    return action();
  } catch (error) {
    if (error instanceof GraphError) throw error;
    throw new GraphError("provider_error");
  }
}

export function readDocument(kind: DocumentKind, bytes: Uint8Array) {
  return guarded(() => project(kind, inspect(kind, unpack(bytes))));
}

function checkText(text: string) {
  if (typeof text !== "string" || !text || text.length > 4000 || text !== text.trim() ||
      /[\p{Cc}\p{Cs}\uFFFE\uFFFF\u2028\u2029]/u.test(text)) throw new GraphError("invalid_arguments");
}

function escapeText(text: string) {
  return text.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;").replaceAll("\r", "&#13;");
}

export function updateDocument(kind: "docx" | "pptx", bytes: Uint8Array, find: string, replacement: string) {
  checkText(find);
  checkText(replacement);
  if (find === replacement || (kind !== "pptx" && kind !== "docx")) throw new GraphError("invalid_arguments");
  return guarded(() => {
    const parts = unpack(bytes);
    const edit: Edit = { find, replacement };
    const before = project(kind, inspect(kind, parts), edit);
    const index = before.text.indexOf(find);
    if (!edit.change || before.truncated || index < 0 || index !== before.text.lastIndexOf(find)) {
      throw new GraphError("invalid_arguments");
    }
    const expected = before.text.slice(0, index) + replacement + before.text.slice(index + find.length);
    bounded(expected.length <= limit);
    parts.set(edit.change.path, new TextEncoder().encode(edit.change.xml));
    const result = pack(parts);
    const saved = unpack(result);
    requirePart(saved.size === parts.size);
    for (const [path, bytes] of parts) {
      const member = saved.get(path);
      requirePart(member && member.length === bytes.length && bytes.every((byte, i) => member[i] === byte));
    }
    const after = project(kind, inspect(kind, saved));
    requirePart(!after.truncated && after.text === expected);
    return result;
  });
}

export function createDocument(kind: "docx" | "pptx", text: string) {
  checkText(text);
  if (kind !== "pptx" && kind !== "docx") throw new GraphError("invalid_arguments");
  return guarded(() => {
    const bytes = build(kind, escapeText(text));
    requirePart(readDocument(kind, bytes).text === text);
    return bytes;
  });
}
