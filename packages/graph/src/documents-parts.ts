import { SaxesParser, type SaxesTagNS } from "saxes";
import { bounded, requirePart, type Parts } from "./documents-archive.ts";

export const office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export const rels = "http://schemas.openxmlformats.org/package/2006/relationships";
export const types = "http://schemas.openxmlformats.org/package/2006/content-types";
const vml = "urn:schemas-microsoft-com:vml";
export const word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
export const slides = "http://schemas.openxmlformats.org/presentationml/2006/main";
export const drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
export const sheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
export const main = { docx: "word/document.xml", pptx: "ppt/presentation.xml", xlsx: "xl/workbook.xml" };
export type DocumentKind = keyof typeof main;
export const mime = "application/vnd.openxmlformats-officedocument.";
export const documentMime = Object.freeze({
  docx: mime + "wordprocessingml.document",
  pptx: mime + "presentationml.presentation",
  xlsx: mime + "spreadsheetml.sheet",
});

type Element = { tag: SaxesTagNS; text: string; begin: number; end: number };
type Visitor = (element: Element, ancestors: readonly Element[]) => void;
const forbidden = /^(?:script|object|oleObject|vbaProject|macro|activeX|embeddedObject|binaryData|binData|customUI|movie|applet|iframe|embed|control|altChunk|instrText|fldSimple|fldChar|attachedTemplate|externalReference|externalLink|ddeLink|webQuery|connection|hlinkClick|hlinkHover|hyperlink|audioFile|videoFile|contentPart|subDoc|include|import|mailMerge|dataBinding)$/i;

// SAX traversal keeps only the current ancestors. Reject DTD, non-UTF-8
// declarations, processing instructions, active markup and ambiguous edits.
export function walk(xml: string, visit: Visitor) {
  requirePart(!/<!DOCTYPE|<!ENTITY/i.test(xml));
  const parser = new SaxesParser({ xmlns: true });
  const stack: Element[] = [];
  let attributes = 0, events = 0;
  parser.on("xmldecl", decl => requirePart(decl.version === "1.0" &&
    (!decl.encoding || decl.encoding.toLowerCase() === "utf-8")));
  const reject = () => requirePart(false);
  parser.on("doctype", reject);
  parser.on("processinginstruction", reject);
  parser.on("cdata", reject);
  parser.on("attribute", attr => {
    bounded(++attributes <= 96 && attr.name.length <= 128 && attr.value.length <= 8192 &&
      (attr.prefix !== "xmlns" && attr.name !== "xmlns" || attr.value.length <= 512));
    requirePart(!/^(?:base|href|src|action|macro|onload|onclick|codebase)$/i.test(attr.local));
  });
  parser.on("opentag", tag => {
    bounded(stack.length < 64 && ++events <= 60_000 && tag.name.length <= 128);
    attributes = 0;
    requirePart(!forbidden.test(tag.local));
    const element = { tag, text: "", begin: parser.position, end: 0 };
    stack.push(element);
  });
  parser.on("text", text => {
    const last = stack.at(-1);
    if (last) last.text += text;
  });
  parser.on("closetag", tag => {
    const element = stack.pop();
    requirePart(element);
    element.end = parser.position;
    if (tag.uri === sheet && (tag.local === "f" || tag.local === "definedName")) {
      // Saved results only. Reject DDE, external workbook references and
      // commands that can initiate I/O even if no external part is present.
      requirePart(!/[|[\]]|(?:WEBSERVICE|HYPERLINK|RTD|CALL|EXEC|REGISTER|IMPORTDATA|IMAGE)\s*\(/i.test(element.text));
    }
    visit(element, stack);
  });
  parser.write(xml).close();
}

export function attribute(tag: SaxesTagNS, name: string) {
  const value = tag.attributes[name]?.value;
  requirePart(value);
  return value;
}

const relationshipMime = "application/vnd.openxmlformats-package.relationships+xml";
const allowedTypes = new Set([
  "application/xml", "application/vnd.openxmlformats-package.core-properties+xml", "application/vnd.ms-word.stylesWithEffects+xml",
  ...["customXmlProperties", "custom-properties", "extended-properties", "theme", "drawing", "drawingml.chart",
    ...["styles", "fontTable", "numbering", "settings", "webSettings", "header", "footer", "footnotes",
      "endnotes", "comments"].map(s => "wordprocessingml." + s),
    ...["slide", "slideLayout", "slideMaster", "notesMaster", "notesSlide", "viewProps", "presProps",
      "tableStyles"].map(s => "presentationml." + s),
    ...["worksheet", "sharedStrings", "styles", "table", "calcChain"].map(s => "spreadsheetml." + s),
  ].map(s => mime + s + "+xml"),
]);

function contentTypes(kind: DocumentKind, parts: Parts, xml: string) {
  const defaults = new Map<string, string>(), overrides = new Map<string, string>();
  walk(xml, ({ tag }, parents) => {
    requirePart(tag.uri === types && parents.length <= 1);
    if (!parents.length) return requirePart(tag.local === "Types");
    const specific = tag.local === "Override";
    requirePart(specific || tag.local === "Default");
    const key = attribute(tag, specific ? "PartName" : "Extension");
    const map = specific ? overrides : defaults;
    requirePart(!map.has(key.toLowerCase()) && (!specific || (key.startsWith("/") && parts.has(key.slice(1)))));
    const type = attribute(tag, "ContentType");
    requirePart(!/macroEnabled|vbaProject|activeX|oleObject/i.test(type));
    map.set(key.toLowerCase(), type);
  });
  const result = new Map<string, string>();
  for (const [name, bytes] of parts) {
    if (name === "[Content_Types].xml") continue;
    const ext = name.slice(name.lastIndexOf(".") + 1);
    const type = overrides.get("/" + name.toLowerCase()) ?? defaults.get(ext);
    requirePart(type && !/(?:^|\/)(?:_xmlsignatures|activeX|embeddings|externalLinks|macrosheets|customUI|vbaProject)(?:\/|\.)/i.test(name));
    if (name === main[kind]) requirePart(type === documentMime[kind] + ".main+xml");
    else if (ext === "rels") requirePart(type === relationshipMime);
    else if (ext === "xml") requirePart(allowedTypes.has(type));
    else if (ext === "png") requirePart(type === "image/png" && [137, 80, 78, 71, 13, 10, 26, 10].every((b, i) => bytes[i] === b));
    else if (ext === "jpg" || ext === "jpeg") requirePart(type === "image/jpeg" && bytes[0] === 255 && bytes[1] === 216 && bytes[2] === 255);
    else requirePart(kind === "pptx" && /^ppt\/printerSettings\/printerSettings\d+\.bin$/.test(name) &&
      type === mime + "presentationml.printerSettings");
    result.set(name, type);
  }
  return result;
}

const allowedRelationships = new Set([
  rels + "/metadata/core-properties", rels + "/metadata/thumbnail",
  "http://schemas.microsoft.com/office/2007/relationships/stylesWithEffects",
  ...["officeDocument", "custom-properties", "extended-properties", "theme", "image", "styles", "numbering",
    "fontTable", "settings", "webSettings", "header", "footer", "footnotes", "endnotes", "comments",
    "customXml", "customXmlProps", "slide", "slideLayout", "slideMaster", "presProps", "viewProps", "notesMaster",
    "notesSlide", "tableStyles", "printerSettings", "worksheet", "sharedStrings", "table", "calcChain",
    "drawing", "chart"].map(s => office + "/" + s),
]);

type Link = { type: string; path: string };
function relationships(owner: string, xml: string, parts: Parts) {
  const links = new Map<string, Link>();
  walk(xml, ({ tag }, parents) => {
    requirePart(tag.uri === rels && parents.length <= 1);
    if (!parents.length) return requirePart(tag.local === "Relationships");
    const id = attribute(tag, "Id"), type = attribute(tag, "Type"), target = attribute(tag, "Target");
    requirePart(tag.local === "Relationship" && !links.has(id) && allowedRelationships.has(type) &&
      (tag.attributes.TargetMode?.value ?? "Internal") === "Internal" && target.length <= 256 &&
      /^\/?[a-zA-Z0-9_.-]+(?:\/[a-zA-Z0-9_.-]+)*$/.test(target));
    const path = target.startsWith("/") ? [] : owner.split("/").slice(0, -1);
    for (const segment of target.replace(/^\//, "").split("/")) {
      if (segment === "..") requirePart(path.pop());
      else path.push(segment);
    }
    const resolved = path.join("/");
    requirePart(parts.has(resolved) && !resolved.endsWith(".rels") &&
      (type !== office + "/officeDocument" || !owner));
    bounded(links.size < 512);
    links.set(id, { type, path: resolved });
  });
  return links;
}

export function hiddenWordProperty(tag: SaxesTagNS) {
  if (tag.uri !== word || !["vanish", "webHidden", "specVanish"].includes(tag.local)) return false;
  const value = Object.values(tag.attributes).find(attr => attr.uri === word && attr.local === "val")?.value;
  if (value === undefined || ["1", "true", "on"].includes(value)) return true;
  requirePart(["0", "false", "off"].includes(value));
  return false;
}

export function inspect(kind: DocumentKind, parts: Parts) {
  const xml = new Map<string, string>();
  const decoder = new TextDecoder("utf-8", { fatal: true, ignoreBOM: true });
  let delimiters = 0;
  for (const [name, bytes] of parts) {
    if (!/\.(?:xml|rels)$/.test(name)) continue;
    // Bound total parser work across all parts, including unused content.
    for (const byte of bytes) if (byte === 60 || byte === 38) delimiters++;
    bounded(delimiters <= 180_000);
    xml.set(name, decoder.decode(bytes));
  }
  function get(name: string) {
    const content = xml.get(name);
    requirePart(content);
    return content;
  }
  const partTypes = contentTypes(kind, parts, get("[Content_Types].xml"));
  const root = main[kind];
  let links = new Map<string, Link>();
  const entry = [...relationships("", get("_rels/.rels"), parts).values()]
    .filter(link => link.type === office + "/officeDocument");
  requirePart(entry.length === 1 && entry[0]?.path === root);
  for (const [name, content] of xml) {
    if (name === "_rels/.rels" || name === "[Content_Types].xml") continue;
    if (name.endsWith(".rels")) {
      const match = /^(.*\/)?_rels\/([^/]+)\.rels$/.exec(name);
      requirePart(match);
      const owner = (match[1] ?? "") + match[2];
      requirePart(parts.has(owner));
      const refs = relationships(owner, content, parts);
      if (owner === root) links = refs;
    } else {
      walk(content, ({ tag }) => {
        if (kind !== "docx") return;
        // VML style and group inheritance can hide otherwise ordinary runs.
        // Template settings can carry harmless v:ext attributes without shapes.
        requirePart(tag.uri !== vml && !(tag.uri === word && tag.local === "pict"));
        // A hidden property in a separate part can affect a derived style.
        if (name !== root) requirePart(!hiddenWordProperty(tag));
      });
    }
  }
  return { get, links, partTypes };
}
