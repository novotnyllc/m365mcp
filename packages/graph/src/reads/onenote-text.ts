import { Buffer } from "node:buffer";
import { parse, type DefaultTreeAdapterTypes as Tree } from "parse5";
import { GraphError } from "../mail.ts";

function invalid(): never {
  throw new GraphError("provider_error");
}

// Accept common OneNote layout and typography only. Do not interpret external
// stylesheets, CSS selectors, positioning tricks or custom properties.
export function simpleStyle(style: string) {
  return style.split(";").every(part => {
    const declaration = part.trim().toLowerCase();
    if (!declaration) return true;
    const [name, value, extra] = declaration.split(":").map(s => s.trim());
    if (extra !== undefined || !value) return false;
    switch (name) {
      case "position": return value === "absolute";
      case "left": case "top": case "width": case "margin": case "margin-top": case "margin-bottom":
        return /^(?:0|\d{1,4}(?:\.\d+)?(?:px|pt|in))$/.test(value);
      case "font-family": return value.split(",").every(font => /^(?:[\w -]+|"[\w -]+"|'[\w -]+')$/.test(font.trim()));
      case "font-size": return /^(?:[89]|[1-9]\d)(?:\.\d+)?(?:px|pt)$/.test(value);
      case "font-weight": return /^(?:normal|bold|[1-9]00)$/.test(value);
      case "font-style": return /^(?:normal|italic)$/.test(value);
      case "color": return /^(?:black|#000|#000000)$/.test(value);
      case "text-align": return /^(?:left|right|center|justify)$/.test(value);
      default: return false;
    }
  });
}

const block = /^(?:body|div|p|h[1-6]|ol|ul|li|table|thead|tbody|tfoot|tr|th|td|blockquote|pre)$/;
const inline = /^(?:span|strong|em|b|i|u|s|sub|sup|code)$/;

const maxNoteBytes = 65_536;

function parseNote(html: string) {
  if (html.length > maxNoteBytes || new TextEncoder().encode(html).length > maxNoteBytes ||
      html.split("<", 2050).length > 2049) throw new GraphError("too_large");
  if (!html.isWellFormed()) invalid();
  return parse(html, {
    sourceCodeLocationInfo: true,
    onParseError(error) { if (error.code !== "missing-doctype") invalid(); },
  });
}

// The v1.0 onenotePage.content stream is base64url HTML. A filtered preview
// cannot confirm a write because it drops subtrees and collapses whitespace.
export function confirmsNoteText(content: unknown, title: string, text: string) {
  if (typeof content !== "string" || !content || content.length > 4 * Math.ceil(maxNoteBytes / 3)) return false;
  const bytes = Buffer.from(content, "base64url");
  if (bytes.length > maxNoteBytes) return false;
  const canonical = bytes.toString("base64url");
  if (content !== canonical && content !== canonical.padEnd(Math.ceil(canonical.length / 4) * 4, "=")) return false;
  const document = parseNote(new TextDecoder("utf-8", { fatal: true }).decode(bytes));
  const paragraphs: string[] = [];
  let hasTitle = false;
  function visit(node: Tree.ChildNode, depth: number, inParagraph: boolean) {
    if (depth > 64) invalid();
    if ("value" in node) {
      if (inParagraph) paragraphs[paragraphs.length - 1] += node.value;
      else if (/[^\t\r\n ]/.test(node.value)) invalid();
      return;
    }
    if (!("tagName" in node)) {
      if (node.nodeName !== "#documentType") invalid();
      return;
    }
    const tag = node.tagName;
    const loc = node.sourceCodeLocation;
    if (tag === "body" && !loc?.startTag) invalid();
    if (loc && !loc.endTag && tag !== "br" && tag !== "meta") invalid();
    if (tag === "meta" && node.parentNode?.nodeName === "head" &&
        node.attrs.every(attr => ["name", "content", "charset"].includes(attr.name))) return;
    if (node.attrs.some(attr => attr.name === "style" ? !simpleStyle(attr.value) :
      !["lang", "id", "data-id", "class", "xmlns"].includes(attr.name))) invalid();
    if (tag === "title") {
      const [value] = node.childNodes;
      if (hasTitle || node.parentNode?.nodeName !== "head" || node.childNodes.length !== 1 ||
          !value || !("value" in value) || value.value !== title) invalid();
      hasTitle = true;
      return;
    }
    if (inParagraph) {
      if (tag === "br") paragraphs[paragraphs.length - 1] += "\n";
      else if (tag !== "span") invalid();
    } else if (tag === "p") paragraphs.push("");
    else if (!["html", "head", "body", "div"].includes(tag)) invalid();
    for (const child of node.childNodes) visit(child, depth + 1, inParagraph || tag === "p");
  }
  for (const child of document.childNodes) visit(child, 0, false);
  return paragraphs.join("\n") === text;
}

// Read text nodes only. Never serialize a node, dereference a URL or return
// attributes, page titles, link labels, image captions or object fallbacks.
export function extractNoteText(html: string): string {
  const document = parseNote(html);
  const chunks: string[] = [];
  let hasBody = false;
  function visit(node: Tree.ChildNode, depth: number) {
    if (depth > 64) throw new GraphError("too_large");
    if ("value" in node) {
      if (hasBody) chunks.push(node.value.replace(/[\t\r\n ]+/g, " "));
      return;
    }
    if (!("tagName" in node)) return;
    const tag = node.tagName;
    if (tag === "style" || tag === "link" || tag === "base") invalid();
    const loc = node.sourceCodeLocation;
    if (tag === "body") {
      if (!loc?.startTag || !loc.endTag) invalid();
      hasBody = true;
    }
    if (tag !== "html" && tag !== "head" && !block.test(tag) && !inline.test(tag)) {
      chunks.push(tag === "br" ? "\n" : " ");
      return;
    }
    if (loc && !loc.endTag) invalid();
    for (const { name, value } of node.attrs) {
      if (/^(?:hidden|inert|aria-hidden|popover|color|bgcolor|background)$/i.test(name) ||
          name === "style" && !simpleStyle(value)) invalid();
    }
    if (block.test(tag)) chunks.push("\n");
    for (const child of node.childNodes) visit(child, depth + 1);
    if (block.test(tag)) chunks.push("\n");
  }
  for (const child of document.childNodes) visit(child, 0);
  const text = chunks.join("").split("\n").map(line => line.trim().replace(/ +/g, " ")).filter(Boolean).join("\n");
  if (text.length > 4096) throw new GraphError("too_large");
  if (!hasBody || !text || /[<>\p{Cc}\p{Cf}\uFFFD]/u.test(text.replaceAll("\n", "")) ||
      /(?:\/\/|(?:https?|mailto|javascript|data|file|onenote|ftp):|www\.)/i.test(text)) invalid();
  return text;
}
