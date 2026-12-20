import { Buffer } from "node:buffer";
import { SaxesParser } from "saxes";
import { z } from "zod";
import { readBytes } from "./bytes.ts";
import type { ReadSpec } from "./contracts.ts";
import { validateJpeg } from "./jpeg.ts";
import { GraphError, id, object } from "./mail.ts";
import type { MediaCall } from "./media.ts";
import type { resolveReferences } from "./references.ts";
import { simpleStyle } from "./reads/onenote-text.ts";

const root = "https://graph.microsoft.com/v1.0/me/onenote/";
const resource = "/me/onenote/resources/{onenoteResource-id}/content";
const page = "/me/onenote/pages/{onenotePage-id}";
const operation = "me.onenote.GetResourcesContent";
const selected = "id,lastModifiedDateTime";
const expanded = "parentNotebook,parentSection";
const fields = Object.freeze({ mediaType: "string", text: "string", base64: "string" } as const);
const args = Object.freeze({ notebookId: "id", sectionId: "id", pageId: "id", index: "integer", image: "boolean" } as const);

export function noteResourceSpec(shared: boolean) {
  const op = shared ? "onenote.sharedResource" : "onenote.resource";
  const scope = shared ? "Notes.Read.All" : "Notes.Read";
  const consumes = {
    notebookId: { kind: shared ? "onenote.sharedNotebook" : "onenote.notebook",
      from: [shared ? "onenote.sharedNotebooks" : "onenote.notebooks"] },
    sectionId: { kind: shared ? "onenote.sharedSection" : "onenote.section",
      from: [shared ? "onenote.sharedNotebookSections" : "onenote.notebookSections"], parents: ["notebookId"] },
    pageId: { kind: shared ? "onenote.sharedPage" : "onenote.page",
      from: [shared ? "onenote.sharedPages" : "onenote.pages"], parents: ["sectionId"] },
  };
  return { op, scope, path: resource, operationId: operation, documentation: "resource-get",
    binary: "noteResource", args, consumes, fields } as const;
}

export function noteResourceHelpers(spec: ReadSpec, bound: Set<string>) {
  const expected = noteResourceSpec(spec.op === "onenote.sharedResource");
  if (spec.method !== "GET" || spec.version !== "v1.0" || spec.target !== "me" || spec.source !== "OneNote" ||
      Object.keys(spec).some(key => !Object.hasOwn(expected, key) && ![
        "method", "version", "target", "source", "revision", "effect", "paging", "topic", "label", "description", "terms", "example",
      ].includes(key)) ||
      Object.entries(expected).some(([key, value]) => JSON.stringify(Reflect.get(spec, key)) !== JSON.stringify(value))) {
    throw new Error("Invalid OneNote resource reader");
  }
  for (const key of Object.keys(args)) bound.add(key);
  const common = { version: "v1.0", method: "GET", scope: spec.scope, authority: spec.op,
    consumer: operation, documentation: "page-get", body: null };
  return [
    { ...common, operationId: "me.onenote.GetPages", path: page, select: selected, expand: expanded },
    { ...common, operationId: "me.onenote.GetPagesContent", path: page + "/content" },
  ];
}

function invalid(): never { throw new GraphError("provider_error"); }

// The resource guide documents service-generated /$value endpoints in page
// output. Only the opaque ID survives. Never fetch a URL from the page.
function resourceId(base: string, value?: string) {
  const prefix = [base, base.replaceAll("%2C", ",")].find(root => value?.startsWith(root));
  if (!prefix || !value) invalid();
  const match = /^resources\/([\w-]{1,128}(?:![\w-]{1,128}){0,3})\/\$value$/.exec(value.slice(prefix.length));
  if (!match?.[1]) invalid();
  return match[1];
}

const layout = /^(?:div|p|span|br|a|b|strong|i|em|u|s|sub|sup|code|h[1-6]|ol|ul|li|table|thead|tbody|tfoot|tr|th|td|blockquote|pre|object|img)$/;
const imageAttributes = new Set(["src", "data-src-type", "data-fullres-src", "data-fullres-src-type", "width", "height", "alt"]);
const fileAttributes = new Set(["data", "data-attachment", "type"]);

// Restrict output to well-formed XHTML. A requested ordinal counts all image
// and file elements, including unsupported types, in document order.
function linkedResource(base: string, html: string, index: number, image: boolean) {
  if (/<!ENTITY/i.test(html)) invalid();
  const parser = new SaxesParser();
  const stack: string[] = [];
  let found: string | undefined;
  let count = 0;
  let body = false;
  let nodes = 0;
  parser.on("xmldecl", decl => {
    if (decl.version !== "1.0" || decl.encoding && decl.encoding.toLowerCase() !== "utf-8") invalid();
  });
  parser.on("error", invalid);
  parser.on("processinginstruction", invalid);
  parser.on("cdata", invalid);
  parser.on("doctype", value => { if (value.trim().toLowerCase() !== "html") invalid(); });
  let attributesStart = 0;
  parser.on("opentagstart", () => { attributesStart = parser.position; });
  parser.on("opentag", ({ name, attributes: attrs, isSelfClosing }) => {
    if (++nodes > 2048 || stack.length >= 64 || !stack.length && name !== "html" ||
        !/^[a-z][a-z0-9]*$/.test(name) || stack.includes("object") || stack.includes("img") ||
        attrs.xmlns !== undefined && (name !== "html" || attrs.xmlns !== "http://www.w3.org/1999/xhtml") ||
        stack.length === 1 && !(name === "body" || name === "head" && !body) ||
        stack[1] === "head" && (stack.length !== 2 || (name !== "title" && name !== "meta") ||
          name === "title" && isSelfClosing || "http-equiv" in attrs) ||
        stack[1] === "body" && !layout.test(name)) invalid();
    if (name === "body") {
      if (body || stack.length !== 1) invalid();
      body = true;
    }
    if (Object.keys(attrs).some(k => !/^[a-z][\w-]*$/.test(k) || k !== k.toLowerCase() ||
        /^(?:on|hidden$|inert$|aria-hidden$|popover$)/.test(k)) ||
        attrs.style && !simpleStyle(attrs.style)) invalid();
    if ((name === "object" || name === "img") && ++count === index) {
      // Match only the literal output attributes. Do not reinterpret entities,
      // alternate renderers, fallback trees or URLs supplied as page text.
      const allowed = name === "img" ? imageAttributes : fileAttributes;
      if (!isSelfClosing || stack[1] !== "body" || stack.slice(2).some(tag => !["div", "p", "span"].includes(tag)) ||
          html.slice(attributesStart, parser.position).includes("&") ||
          Object.keys(attrs).some(k => !allowed.has(k) && !["id", "data-id", "style"].includes(k))) invalid();
      if (name === "img") {
        // src is also accepted as user input. Fetch only the original
        // resource identified by the output-only data-fullres-src.
        if (!image || attrs["data-fullres-src-type"] !== "image/jpeg" ||
            !["image/jpeg", "image/png"].includes(attrs["data-src-type"] ?? "") ||
            [attrs.width, attrs.height].some(n => n !== undefined && !/^[1-9][0-9]{0,4}$/.test(n))) invalid();
        resourceId(base, attrs.src);
        found = resourceId(base, attrs["data-fullres-src"]);
      } else {
        const filename = attrs["data-attachment"] ?? "";
        if (attrs.type !== (image ? "image/jpeg" : "text/plain") ||
            !/^[\p{L}\p{N}_ -]{1,120}\.(?:txt|jpe?g)$/iu.test(filename) ||
            image === /\.txt$/i.test(filename)) invalid();
        found = resourceId(base, attrs.data);
      }
    }
    stack.push(name);
  });
  parser.on("closetag", () => { stack.pop(); });
  parser.write(html).close();
  if (!found) invalid();
  return found;
}

type Row = Record<string, unknown>;
export async function readNoteResource(url: URL, values: unknown, proof: Awaited<ReturnType<typeof resolveReferences>> | undefined,
  metadata: (url: string) => Promise<Row>, send: (call: MediaCall) => Promise<Row>) {
  if (!object(values) || !proof) invalid();
  const { pageId, notebookId, sectionId, index, image } = values;
  if (typeof pageId !== "string" || !id.test(pageId) || url.href !== root + "pages/" + encodeURIComponent(pageId) ||
      typeof index !== "number" || !Number.isInteger(index) || index < 1 || index > 10 || typeof image !== "boolean") invalid();
  const shared = proof.ancestors.some(a => a.id === "onenote.sharedPages");
  for (const rule of Object.values(noteResourceSpec(shared).consumes)) {
    if (!proof.ancestors.some(a => a.id === rule.from[0])) invalid();
  }
  const lookup = new URL(url);
  lookup.searchParams.set("$select", selected);
  lookup.searchParams.set("$expand", expanded);
  async function verify() {
    const row = await metadata(lookup.href);
    const book = row.parentNotebook;
    if (row.id !== pageId || ["@odata.nextLink", "@odata.deltaLink", "@removed", "value", "error"].some(key => Object.hasOwn(row, key)) ||
        !object(book) || book.id !== notebookId ||
        typeof book.isShared !== "boolean" || !object(row.parentSection) || row.parentSection.id !== sectionId ||
        row.parentSection.parentNotebook !== undefined && (!object(row.parentSection.parentNotebook) ||
          row.parentSection.parentNotebook.id !== notebookId) ||
        !z.iso.datetime({ offset: true }).safeParse(row.lastModifiedDateTime).success ||
        (shared ? !book.isShared || book.userRole !== "Reader" && book.userRole !== "Contributor" : book.userRole !== "Owner")) invalid();
    return JSON.stringify([row.lastModifiedDateTime, book.userRole, book.isShared]);
  }
  const before = await verify();
  const result = await readLinkedResource(root, pageId, index, image, send);
  if (before !== await verify()) invalid();
  return result;
}

// The base and page ID come exclusively from the protected Graph selector.
// HTML can supply only a bounded opaque ID under the same location.
export async function readLinkedResource(base: string, pageId: string, index: number, image: boolean,
  send: (call: MediaCall) => Promise<Row>) {
  const { key } = await send({ url: base + "pages/" + encodeURIComponent(pageId) + "/content", accept: "text/html", async parse(response, signal, check) {
    const bytes = await readBytes(response, { limit: 65_536, accept: ["text/html"] }, signal, check);
    return { key: linkedResource(base, new TextDecoder("utf-8", { fatal: true }).decode(bytes), index, image) };
  } });
  if (typeof key !== "string") invalid();
  const mediaType = image ? "image/jpeg" : "text/plain";
  return send({ url: base + "resources/" + encodeURIComponent(key) + "/content", accept: mediaType,
    async parse(response, signal, check) {
      const bytes = await readBytes(response, { limit: image ? 10_000 : 4096, accept: [mediaType] }, signal, check);
      if (image) {
        validateJpeg(bytes);
        return { mediaType, text: "", base64: Buffer.from(bytes).toString("base64") };
      }
      const text = new TextDecoder("utf-8", { fatal: true }).decode(bytes);
      if (!text.trim() || /[<>\p{Cc}\p{Cf}\uFFFD]/u.test(text.replaceAll(/[\t\r\n]/g, "")) ||
          /(?:\/\/|(?:https?|mailto|javascript|data|file|onenote|ftp):|www\.)/i.test(text)) invalid();
      return { mediaType, text, base64: "" };
    } });
}
