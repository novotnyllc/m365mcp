import { parse, type DefaultTreeAdapterTypes as Tree } from "parse5";
import { GraphError, object } from "./mail.ts";
import type { Edit } from "./mail-effect-contracts.ts";

function editable(node: Tree.TextNode) {
  for (let parent = node.parentNode; parent && "tagName" in parent; parent = parent.parentNode) {
    if (!/^(html|body|div|p|span|b|strong|em|i|u|font|li|ul|ol|table|tbody|tr|td|h[1-6])$/.test(parent.tagName)) return false;
    for (const { name, value } of parent.attrs) {
      if (/^(hidden|inert|aria-hidden|contenteditable)$/.test(name)) return false;
      if (name === "style" && /transparent/i.test(value)) return false;
      if (name === "style" && !value.split(";").every(rule =>
        !rule.trim() || /^\s*(font-family|font-weight|font-style|color|text-align|margin)\s*:[\w\s#.,'"-]+$/i.test(rule) ||
        /^\s*font-size\s*:\s*[1-9]\d*(\.\d+)?(px|pt)\s*$/i.test(rule))) return false;
    }
  }
  return true;
}

function htmlSpan(source: string, start: number, end: number) {
  if (source.split("<", 4098).length > 4097) throw new GraphError("too_large");
  const document = parse(source, {
    sourceCodeLocationInfo: true,
    onParseError(error) {
      if (error.code !== "missing-doctype") throw new GraphError("unavailable");
    },
  });
  const pending: Tree.Node[] = [document];
  const find = source.slice(start, end);
  let found = false;
  for (let node = pending.pop(); node; node = pending.pop()) {
    if ("tagName" in node && /^(style|link)$/.test(node.tagName)) return false;
    if ("childNodes" in node) pending.push(...node.childNodes);
    const loc = node.sourceCodeLocation;
    if ("value" in node && node.value.includes(find)) {
      // HTML decoding and parser error recovery can make source offsets ambiguous.
      if (found || !loc || loc.startOffset > start || loc.endOffset < end || !editable(node) || /[<&]/.test(node.value) ||
          node.value !== source.slice(loc.startOffset, loc.endOffset)) return false;
      found = true;
    }
  }
  return found;
}

export function editBody(body: unknown, change: NonNullable<Edit["body"]>) {
  if (!object(body) || (body.contentType !== "text" && body.contentType !== "html") ||
      typeof body.content !== "string" || !body.content.isWellFormed()) throw new GraphError("provider_error");
  const { content: source, contentType } = body;
  if (source.length > 120_000) throw new GraphError("too_large");
  const start = source.indexOf(change.find);
  if (start < 0 || start !== source.lastIndexOf(change.find)) throw new GraphError("unavailable");
  const end = start + change.find.length;
  let replacement = change.replace;
  if (contentType === "html") {
    if (!htmlSpan(source, start, end)) throw new GraphError("unavailable");
    replacement = replacement.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;")
      .replace(/\r\n?|\n/g, "<br>");
  }
  // Splice the original bytes. Serializing the DOM would rewrite untouched markup.
  return { contentType, content: source.slice(0, start) + replacement + source.slice(end), source };
}
