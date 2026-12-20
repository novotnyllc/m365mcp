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
  for (const cell of ['<c r="XFE1"><v>1</v></c>', '<c r="A2"><v>1</v></c>', '<c r="A1" t="b"><v>2</v></c>',
    '<c r="A1"><v>not a number</v></c>', '<c r="A1"><v>1</v></c><c r="A1"><v>2</v></c>']) {
    assert.throws(() => readDocument("xlsx", workbook(cell)), GraphError);
  }
  assert.throws(() => readDocument("xlsx", workbook('<c r="A1" t="s"><v>123</v></c>')), GraphError);
  assert.throws(() => readDocument("xlsx", workbook('<c r="A1"><f>WEBSERVICE("x")</f><v>1</v></c>')), GraphError);
});

function modified(part: string, change: (xml: string) => string, kind: "docx" | "pptx" = "docx") {
  const files = unzipSync(createDocument(kind, "Before"));
  const xml = new TextDecoder().decode(files[part]);
  const altered = change(xml);
  assert.notEqual(altered, xml);
  files[part] = encode(altered);
  return zipSync(files);
}

function denied(bytes: Uint8Array, code = "provider_error") {
  assert.throws(() => readDocument("docx", bytes),
    error => error instanceof GraphError && error.code === code && error.message === code);
}

test("malformed, encrypted, overlapping, mis-sized and corrupt ZIP records fail closed", () => {
  const input = createDocument("docx", "Before");
  denied(input.subarray(0, -1));
  denied(new Uint8Array(1_048_577), "too_large");
  for (const fault of ["crc", "length", "offset", "flags", "zip64", "localName", "link", "method", "count"]) {
    const bytes = input.slice();
    const view = new DataView(bytes.buffer);
    const end = bytes.length - 22, central = view.getUint32(end + 16, true);
    const set = (pos: number, value: number) => view.setUint32(pos, value, true);
    switch (fault) {
      case "crc": set(14, 1); set(central + 16, 1); break;
      case "length": set(22, 1); set(central + 24, 1); break;
      case "offset": set(central + 42, 1); break;
      case "flags": view.setUint16(6, 1, true); view.setUint16(central + 8, 1, true); break;
      case "zip64": set(end + 16, 0xffffffff); break;
      case "localName": view.setUint8(30, 0); break;
      case "link": set(central + 38, 0xa0000000); break;
      case "method": view.setUint16(8, 99, true); view.setUint16(central + 10, 99, true); break;
      case "count": set(end + 8, 0x00810081); break;
    }
    denied(bytes, fault === "count" ? "too_large" : "provider_error");
  }
});

test("entry names, duplicate aliases, actual and claimed decompression costs are bounded", () => {
  const files = unzipSync(createDocument("docx", "Before"));
  for (const name of ["../word/document.xml", "WORD/DOCUMENT.xml", "/root.xml", "word\\foo.xml",
    "word/vbaProject.bin", "word/%2e%2e/payload.xml", "word//payload.xml"]) {
    denied(zipSync({ ...files, [name]: encode("<x/>") }));
  }
  denied(zipSync({ ...files, "word/large.xml": new Uint8Array(256_000) }), "too_large");
  // Bounded per part and ratio, but collectively too large.
  const normal = new Uint8Array(900_000);
  for (let i = 0; i < normal.length; i++) normal[i] = ((i % 8191) * (i % 8191)) >>> 4;
  const group = zipSync(Object.fromEntries(Array.from({ length: 5 }, (_, i) => [i + ".xml", normal])));
  assert.ok(group.length < 1_048_576 && group.length * 128 > normal.length * 5);
  denied(group, "too_large");
  const data = zipSync({ ...files, "word/large.xml": encode("small") });
  const view = new DataView(data.buffer), central = view.getUint32(data.length - 6, true);
  view.setUint32(central + 24, 0xffffffff, true);
  denied(data, "too_large");
});

test("no links, entities, script, fields, disguised content, deeply nested XML or diagnostic disclosure", () => {
  for (const target of ["https://example.invalid/secret", "//example.invalid", "../word/document.xml",
    "word%2Fdocument.xml", "word/document.xml#x", "word/document.xml?sig=secret", "word/missing.xml"]) {
    denied(modified("_rels/.rels", xml => xml.replace("word/document.xml", target)));
  }
  denied(modified("_rels/.rels", xml => xml.replace("Target=", 'TargetMode="External" Target=')));
  denied(modified("[Content_Types].xml", xml => xml.replace(documentMime.docx, "application/vnd.ms-word.document.macroEnabled")));
  denied(modified("[Content_Types].xml", xml => xml.replace(".main+xml", ".wrong+xml")));
  for (const prefix of ['<!DOCTYPE d [<!ENTITY a SYSTEM "https://example.invalid/secret">]>',
    '<?xml-stylesheet href="secret"?>', '<?xml version="1.0" encoding="utf-16"?>']) {
    denied(modified("word/document.xml", xml => prefix + xml));
  }
  for (const payload of ["<w:fldSimple/>", "<w:instrText>INCLUDETEXT</w:instrText>", "<w:object/>", "<script/>",
    "<w:altChunk/>", "<w:hyperlink/>", '<x action="secret"/>', "<![CDATA[secret]]>", "&secret;", "<secret>"]) {
    denied(modified("word/document.xml", xml => xml.replace("Before", payload)));
  }
  denied(modified("word/document.xml", xml =>
    xml.replace("Before", "<x>".repeat(70) + "</x>".repeat(70))), "too_large");
  denied(modified("word/document.xml", xml => xml.replace("Before", "<x " +
    Array.from({ length: 100 }, (_, i) => `a${i}="x"`).join(" ") + "/>")), "too_large");
});

test("safe edits preserve unrelated XML, embedded image bytes and the original run boundaries", () => {
  const files = unzipSync(modified("word/document.xml", xml =>
    xml.replace("Before", "🚉 Before</w:t></w:r><w:r><w:t>Other")));
  files["[Content_Types].xml"] = encode(new TextDecoder().decode(files["[Content_Types].xml"])
    .replace("</Types>", '<Default Extension="png" ContentType="image/png"/></Types>'));
  files["word/media/image1.png"] = new Uint8Array(Buffer.from(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=", "base64"));
  const input = zipSync(files);
  const updated = unzipSync(updateDocument("docx", input, "Before", "After"));
  assert.deepEqual(updated["word/media/image1.png"], files["word/media/image1.png"]);
  const xml = (entries: typeof files) => new TextDecoder().decode(entries["word/document.xml"]);
  assert.equal(xml(updated), xml(files).replace("Before", "After"));
  assert.throws(() => updateDocument("docx", input, "BeforeOther", "x"), GraphError);
  const ambiguous = modified("word/document.xml", value => value.replace("Before", "Be<!--comment-->fore"));
  assert.throws(() => updateDocument("docx", ambiguous, "Before", "x"), GraphError);
});

test("truncation preserves UTF-16 and complete workbook records", () => {
  const text = Array.from({ length: 2300 }, (_, i) => i.toString(36).padStart(4, "0")).join("");
  const bytes = modified("word/document.xml", xml => xml.replace("Before", text.slice(0, 7999) + "🚉!"));
  const result = readDocument("docx", bytes);
  assert.equal(result.truncated, true);
  assert.equal(result.text, text.slice(0, 7999));
  const saved = readDocument("xlsx", workbook(`<c r="A1"><v>1</v></c><c r="B1" t="str"><v>${text}</v></c>`));
  assert.equal(saved.truncated, true);
  assert.equal(saved.text, '["Data","A1","1"]');
});

test("PowerPoint follows presentation order and rejects duplicate or dangling slide references", () => {
  const files = unzipSync(createDocument("pptx", "First"));
  const alter = (name: string, from: string, to: string) => {
    const before = new TextDecoder().decode(files[name]);
    assert.ok(before.includes(from));
    files[name] = encode(before.replace(from, to));
  };
  files["ppt/slides/slide2.xml"] = unzipSync(createDocument("pptx", "Second"))["ppt/slides/slide1.xml"] ?? encode("");
  alter("[Content_Types].xml", "</Types>",
    '<Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>');
  alter("ppt/_rels/presentation.xml.rels", "</Relationships>",
    `<Relationship Id="rId3" Type="${office}/slide" Target="slides/slide2.xml"/></Relationships>`);
  alter("ppt/presentation.xml", "<p:sldIdLst>", '<p:sldIdLst><p:sldId id="257" r:id="rId3"/>');
  const bytes = zipSync(files);
  assert.equal(readDocument("pptx", bytes).text, "Second\n\nFirst");
  const updated = updateDocument("pptx", bytes, "Second", "Changed");
  assert.equal(readDocument("pptx", updated).text, "Changed\n\nFirst");
  alter("ppt/presentation.xml", "rId3", "rId2");
  assert.throws(() => readDocument("pptx", zipSync(files)), GraphError);
  alter("ppt/presentation.xml", "rId2", "missing");
  assert.throws(() => readDocument("pptx", zipSync(files)), GraphError);
});
