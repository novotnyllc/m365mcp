import assert from "node:assert/strict";
import test from "node:test";
import { unzipSync, zipSync } from "fflate";
import { createDocument, readDocument, updateDocument } from "../src/documents.ts";
import { documentMime, office, rels, sheet, types } from "../src/documents-parts.ts";
import { GraphError } from "../src/mail.ts";

const encode = (s: string) => new TextEncoder().encode(s);

for (const kind of ["docx", "pptx"] as const) {
  test(kind + " creates deterministic, inert text and changes only the selected XML part", () => {
    const text = 'Alpha & <script>🚊 "Ω"';
    const bytes = createDocument(kind, text);
    assert.deepEqual(createDocument(kind, text), bytes);
    assert.equal(readDocument(kind, bytes).text, text);
    const after = updateDocument(kind, bytes, "Alpha &", "<other>");
    assert.equal(readDocument(kind, after).text, '<other> <script>🚊 "Ω"');
    const parts = unzipSync(bytes), changed = unzipSync(after);
    assert.deepEqual(Object.keys(parts), Object.keys(changed));
    const target = kind === "docx" ? "word/document.xml" : "ppt/slides/slide1.xml";
    for (const name of Object.keys(parts)) if (name !== target) assert.deepEqual(changed[name], parts[name]);
    assert.throws(() => readDocument(kind === "docx" ? "pptx" : "docx", bytes), GraphError);
    assert.throws(() => updateDocument(kind, bytes, "missing", "x"), GraphError);
    assert.throws(() => updateDocument(kind, createDocument(kind, "abc abc"), "abc", "x"), GraphError);
    assert.throws(() => createDocument(kind, "\0x"), GraphError);
  });
}

function workbook(cells: string) {
  const mime = documentMime.xlsx.replace(/sheet$/, "");
  const files = {
    "[Content_Types].xml": `<Types xmlns="${types}">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Override PartName="/xl/workbook.xml" ContentType="${documentMime.xlsx}.main+xml"/>
      <Override PartName="/xl/sharedStrings.xml" ContentType="${mime}sharedStrings+xml"/>
      <Override PartName="/xl/worksheets/sheet1.xml" ContentType="${mime}worksheet+xml"/></Types>`,
    "_rels/.rels": `<Relationships xmlns="${rels}"><Relationship Id="id" Type="${office}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    "xl/workbook.xml": `<workbook xmlns="${sheet}" xmlns:r="${office}"><sheets><sheet name="Data" sheetId="1" r:id="page"/></sheets></workbook>`,
    "xl/_rels/workbook.xml.rels": `<Relationships xmlns="${rels}">
      <Relationship Id="page" Type="${office}/worksheet" Target="/xl/worksheets/sheet1.xml"/>
      <Relationship Id="data" Type="${office}/sharedStrings" Target="sharedStrings.xml"/></Relationships>`,
    "xl/sharedStrings.xml": `<sst xmlns="${sheet}"><si><r><t>A</t></r><r><t>&amp;B</t></r></si></sst>`,
    "xl/worksheets/sheet1.xml": `<worksheet xmlns="${sheet}"><sheetData><row r="1">${cells}</row></sheetData></worksheet>`,
  };
  return zipSync(Object.fromEntries(Object.entries(files).map(([name, xml]) => [name, encode(xml)])));
}

test("saved workbook values retain sheet and cell addresses, never evaluate or expose formulas", () => {
  const bytes = workbook('<c r="A1" t="s"><v>0</v></c><c r="B1"><f>2+2</f><v>99</v></c>' +
    '<c r="C1"><f>1+1</f></c><c r="D1" t="inlineStr"><is><t>Hi</t></is></c>');
  assert.deepEqual(readDocument("xlsx", bytes), {
    format: "xlsx", source: "saved cell values without recalculation", truncated: false,
    text: '["Data","A1","A&B"]\n["Data","B1","99"]\n["Data","D1","Hi"]',
  });
  assert.throws(() => readDocument("xlsx", workbook('<c r="A1" t="s"><v>123</v></c>')), GraphError);
  assert.throws(() => readDocument("xlsx", workbook('<c r="A1"><f>WEBSERVICE("x")</f><v>1</v></c>')), GraphError);
});
