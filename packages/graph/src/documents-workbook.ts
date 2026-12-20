import { z } from "zod";
import { pack } from "./documents-archive.ts";
import { main, mime, office, rels, sheet, types } from "./documents-parts.ts";
import { documentMime, readDocument } from "./documents.ts";
import { GraphError } from "./mail.ts";

// Strings always use inlineStr. Also reject formula-like prefixes and the
// OOXML _xHHHH_ escape convention to keep saved and approved text identical.
const literal = z.string().min(1).max(64)
  .regex(/^[^\p{Cc}\p{Cs}\p{Cf}\uFFFE\uFFFF\u2028\u2029]+$/u)
  .regex(/^(?![=+@-])(?!.*_[xX][0-9a-fA-F]{4}_)\S(?:.*\S)?$/u);
export const workbookRows = z.array(z.array(z.union([literal, z.int().min(-999999999).max(999999999)]))
  .min(1).max(6)).min(1).max(8).describe("Data sheet rows from A1. Use literal text or integers. No formulas.");

export function createWorkbook(input: unknown) {
  const parsed = workbookRows.safeParse(input);
  if (!parsed.success) throw new GraphError("invalid_arguments");
  const lines: string[] = [];
  const rows = parsed.data.map((row, i) => {
    const cells = row.map((value, j) => {
      const address = String.fromCharCode(65 + j) + (i + 1);
      lines.push(JSON.stringify(["Data", address, String(value)]));
      if (typeof value === "number") return `<c r="${address}"><v>${value}</v></c>`;
      const text = value.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;");
      return `<c r="${address}" t="inlineStr"><is><t>${text}</t></is></c>`;
    });
    return `<row r="${i + 1}">${cells.join("")}</row>`;
  });

  const relationship = (type: string, target: string) => `<Relationships xmlns="${rels}">
    <Relationship Id="rId1" Type="${office}/${type}" Target="${target}"/></Relationships>`;
  const files = {
    "[Content_Types].xml": `<Types xmlns="${types}">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Override PartName="/xl/workbook.xml" ContentType="${documentMime.xlsx}.main+xml"/>
      <Override PartName="/xl/worksheets/sheet1.xml" ContentType="${mime}spreadsheetml.worksheet+xml"/></Types>`,
    "_rels/.rels": relationship("officeDocument", main.xlsx),
    "xl/workbook.xml": `<workbook xmlns="${sheet}" xmlns:r="${office}">
      <sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": relationship("worksheet", "worksheets/sheet1.xml"),
    "xl/worksheets/sheet1.xml": `<worksheet xmlns="${sheet}"><sheetData>${rows.join("")}</sheetData></worksheet>`,
  };
  const encoder = new TextEncoder();
  const bytes = pack(new Map(Object.entries(files).map(([name, xml]) => [name, encoder.encode(xml)])));
  const saved = readDocument("xlsx", bytes);
  if (saved.truncated || saved.text !== lines.join("\n")) throw new GraphError("provider_error");
  return bytes;
}
