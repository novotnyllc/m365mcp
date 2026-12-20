import { parse, type DefaultTreeAdapterTypes as Tree } from "parse5";
import { GraphError, object } from "./mail.ts";
import type { Edit } from "./mail-effect-contracts.ts";

// Only simple typography rules. Never resolve selectors, imports, variables or external styles.
function typography(style: string) {
  return style.split(";").every(rule => {
    const parts = rule.trim().toLowerCase().split(":");
    if (!parts[0]) return parts.length === 1;
    if (parts.length !== 2) return false;
    const value = parts[1]?.trim() ?? "";
    switch (parts[0].trim()) {
      case "margin": return /^0(?:in|px|pt|em)?$/.test(value);
      case "font-family": return value.split(",").every(font => /^(?:[\w -]+|"[\w -]+"|'[\w -]+')$/.test(font.trim()));
      case "font-size": return /^(?:[89]|[1-9]\d)(?:\.\d+)?(px|pt)$/.test(value);
      case "font-weight": return /^(normal|bold|[1-9]00)$/.test(value);
      case "font-style": return /^(normal|italic)$/.test(value);
      case "color": return /^(black|#000|#000000)$/.test(value);
      case "text-align": return /^(left|center|right|justify)$/.test(value);
      default: return false;
    }
  });
}

function stylesheet(node: Tree.Element) {
  return node.childNodes.every(child => {
    if (!("value" in child)) return false;
    const rules = child.value.split("}");
    if (rules.pop()?.trim()) return false;
    return rules.every(rule => {
      const [selectors, declarations, extra] = rule.split("{");
      return extra === undefined && declarations !== undefined && typography(declarations) &&
        selectors?.split(",").every(selector => /^(?:[a-z]+|[a-z]*\.[\w-]+)$/i.test(selector.trim()));
    });
  });
}

function editable(node: Tree.TextNode) {
  for (let parent = node.parentNode; parent && "tagName" in parent; parent = parent.parentNode) {
    if (!/^(html|body|div|p|span|b|strong|em|i|u|font|li|ul|ol|table|tbody|tr|td|h[1-6])$/.test(parent.tagName)) return false;
    for (const { name, value } of parent.attrs) {
      if (/^(hidden|inert|aria-hidden|contenteditable|popover|color|bgcolor|background|on.*)$/.test(name)) return false;
      if (name === "style" && !typography(value)) return false;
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
  const find = source.slice(start, end).replace(/\r\n?/g, "\n");
  let found = false;
  for (let node = pending.pop(); node; node = pending.pop()) {
    if ("data" in node && /\[if\b/i.test(node.data)) return false;
    if ("tagName" in node && (node.tagName === "link" || node.tagName === "script" ||
        node.tagName === "style" && !stylesheet(node))) return false;
    if ("childNodes" in node) pending.push(...node.childNodes);
    const loc = node.sourceCodeLocation;
    if ("value" in node && node.value.includes(find)) {
      // parse5 normalizes line endings. Only compare normalized text, never splice it.
      if (node.value.indexOf(find) !== node.value.lastIndexOf(find)) return false;
      if (found || !loc || loc.startOffset > start || loc.endOffset < end || !editable(node) || /[<&]/.test(node.value) ||
          node.value !== source.slice(loc.startOffset, loc.endOffset).replace(/\r\n?/g, "\n")) return false;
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
