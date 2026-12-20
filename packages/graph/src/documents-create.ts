import { pack } from "./documents-archive.ts";
import { documentMime, drawing, main, mime, office, rels, slides, types, word } from "./documents-parts.ts";

function relationships(...links: [string, string][]) {
  return `<Relationships xmlns="${rels}">` + links.map(([kind, path], i) =>
    `<Relationship Id="rId${i + 1}" Type="${office}/${kind}" Target="${path}"/>`).join("") + "</Relationships>";
}

const namespaces = `xmlns:p="${slides}" xmlns:a="${drawing}" xmlns:r="${office}"`;
const group = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>';
const map = 'bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" ' +
  'accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"';
const colors = {
  dk1: "000000", lt1: "FFFFFF", dk2: "243348", lt2: "F2F5FA", accent1: "336699", accent2: "379365",
  accent3: "C35636", accent4: "8266B0", accent5: "B48C29", accent6: "147788", hlink: "0044CC", folHlink: "67378C",
};
const font = '<a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/>';
const fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
const theme = `<a:theme xmlns:a="${drawing}" name="Plain"><a:themeElements><a:clrScheme name="Plain">
  ${Object.entries(colors).map(([k, v]) => `<a:${k}><a:srgbClr val="${v}"/></a:${k}>`).join("")}
  </a:clrScheme><a:fontScheme name="Plain"><a:majorFont>${font}</a:majorFont><a:minorFont>${font}</a:minorFont>
  </a:fontScheme><a:fmtScheme name="Plain"><a:fillStyleLst>${fill.repeat(3)}</a:fillStyleLst>
  <a:lnStyleLst>${`<a:ln w="12700">${fill}</a:ln>`.repeat(3)}</a:lnStyleLst>
  <a:effectStyleLst>${"<a:effectStyle><a:effectLst/></a:effectStyle>".repeat(3)}</a:effectStyleLst>
  <a:bgFillStyleLst>${fill.repeat(3)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;

function presentation(text: string) {
  return {
    "ppt/presentation.xml": `<p:presentation ${namespaces}>
      <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
      <p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst>
      <p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`,
    "ppt/_rels/presentation.xml.rels": relationships(["slideMaster", "slideMasters/slideMaster1.xml"], ["slide", "slides/slide1.xml"]),
    "ppt/theme/theme1.xml": theme,
    "ppt/slideMasters/slideMaster1.xml": `<p:sldMaster ${namespaces}><p:cSld><p:spTree>${group}</p:spTree></p:cSld>
      <p:clrMap ${map}/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>`,
    "ppt/slideMasters/_rels/slideMaster1.xml.rels": relationships(["slideLayout", "../slideLayouts/slideLayout1.xml"],
      ["theme", "../theme/theme1.xml"]),
    "ppt/slideLayouts/slideLayout1.xml": `<p:sldLayout ${namespaces} type="blank" preserve="1">
      <p:cSld name="Blank"><p:spTree>${group}</p:spTree></p:cSld></p:sldLayout>`,
    "ppt/slideLayouts/_rels/slideLayout1.xml.rels": relationships(["slideMaster", "../slideMasters/slideMaster1.xml"]),
    "ppt/slides/slide1.xml": `<p:sld ${namespaces}><p:cSld><p:spTree>${group}<p:sp>
      <p:nvSpPr><p:cNvPr id="2" name="Text"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="457200" y="457200"/><a:ext cx="11277600" cy="5943600"/></a:xfrm>
      <a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
      <p:txBody><a:bodyPr><a:normAutofit/></a:bodyPr><a:p><a:r><a:rPr sz="2000"/><a:t>${text}</a:t></a:r></a:p></p:txBody>
      </p:sp></p:spTree></p:cSld></p:sld>`,
    "ppt/slides/_rels/slide1.xml.rels": relationships(["slideLayout", "../slideLayouts/slideLayout1.xml"]),
  };
}

export function build(kind: "docx" | "pptx", escaped: string) {
  const overrides = {
    [main[kind]]: documentMime[kind] + ".main+xml",
    ...(kind === "pptx" && {
      "ppt/theme/theme1.xml": mime + "theme+xml",
      "ppt/slideMasters/slideMaster1.xml": mime + "presentationml.slideMaster+xml",
      "ppt/slideLayouts/slideLayout1.xml": mime + "presentationml.slideLayout+xml",
      "ppt/slides/slide1.xml": mime + "presentationml.slide+xml",
    }),
  };
  const files = {
    "[Content_Types].xml": `<Types xmlns="${types}">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      ${Object.entries(overrides).map(([path, type]) => `<Override PartName="/${path}" ContentType="${type}"/>`).join("")}</Types>`,
    "_rels/.rels": relationships(["officeDocument", main[kind]]),
    ...(kind === "docx" ? {
      "word/document.xml": `<w:document xmlns:w="${word}"><w:body><w:p><w:r><w:t>${escaped}</w:t></w:r></w:p></w:body></w:document>`,
    } : presentation(escaped)),
  };
  const encoder = new TextEncoder();
  return pack(new Map(Object.entries(files).map(([name, xml]) => [name, encoder.encode(xml)])));
}
