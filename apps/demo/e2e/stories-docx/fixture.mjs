// The DOCX files the Word story cases run on (docs/stories/docx.md), written here as plain XML so
// a reader sees every byte: no private file, nothing copied from elsewhere. One small file per
// "where" (body, heading, bold run, table cell, list item, header, footer), so each reopen after an
// edit lays out little: it holds that where's two paragraphs per script (Latin, Chinese, Arabic)
// and one empty paragraph, between a paragraph before and one after. A context is one of those
// paragraphs plus a selection kind. Every text is short enough to stay on one line.
import { BlobWriter, TextReader, ZipWriter } from "@zip.js/zip.js";

export const SCRIPTS = ["latin", "cjk", "rtl"];
export const WHERES = ["body", "heading", "bold", "cell", "list", "header", "footer"];

/** Text of paragraph `n` (0 or 1) of one where and script. Unique in the file, so a case finds it by text. */
export function textOf(where, script, n) {
  const W = { body: "Body", heading: "Heading", bold: "Bold", cell: "Cell", list: "Item", header: "Header", footer: "Footer" }[where];
  const C = { body: "正文", heading: "标题", bold: "粗体", cell: "表格", list: "列表", header: "页眉", footer: "页脚" }[where];
  const A = { body: "متن", heading: "عنوان", bold: "عريض", cell: "خلية", list: "بند", header: "رأس", footer: "تذييل" }[where];
  const k = ["one", "two"][n];
  if (script === "latin") return `${W} ${k} has some words here.`;
  if (script === "cjk") return `${C}第${n ? "二" : "一"}段里有一些中文字。`;
  return `${A} ${n ? "ثاني" : "أول"} فيه بعض الكلمات هنا`;
}

const esc = (s) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

/** One paragraph of a where and script ("" text: the empty one). */
function para(where, script, text) {
  const rtl = script === "rtl";
  const ppr = [where === "heading" ? '<w:pStyle w:val="Heading1"/>' : "", where === "list" ? '<w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>' : "", rtl ? "<w:bidi/>" : ""].join("");
  const rpr = [where === "bold" ? "<w:b/>" : "", rtl ? "<w:rtl/>" : "", script === "cjk" ? '<w:rFonts w:eastAsia="SimSun"/>' : ""].join("");
  // The bold where's text is bold, its paragraph marks are not (as in most files), except the
  // empty paragraph's: an empty bold paragraph types bold.
  const markRpr = where === "bold" && !text ? "<w:rPr><w:b/></w:rPr>" : "";
  const pPr = ppr || markRpr ? `<w:pPr>${ppr}${markRpr}</w:pPr>` : "";
  const run = text ? `<w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ""}<w:t xml:space="preserve">${esc(text)}</w:t></w:r>` : "";
  return `<w:p>${pPr}${run}</w:p>`;
}

/** Paragraphs of one where, in file order: latin 0, latin 1, cjk 0, cjk 1, rtl 0, rtl 1, empty. */
export function placesOf(where) {
  const out = [];
  for (const s of SCRIPTS) for (const n of [0, 1]) out.push({ where, script: s, n, text: textOf(where, s, n) });
  out.push({ where, script: null, n: 0, text: "" });
  return out;
}

const parasXml = (where) => placesOf(where).map((p) => para(where, p.script ?? "latin", p.text)).join("");

function cell(where) {
  return `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${where}</w:tc>`;
}

/** Body XML of the fixture for one where: a paragraph before, the where's paragraphs, one after. */
function bodyOf(where) {
  const before = '<w:p><w:r><w:t>Before the places.</w:t></w:r></w:p>';
  const after = '<w:p><w:r><w:t>After the places.</w:t></w:r></w:p>';
  if (where === "header" || where === "footer") return '<w:p><w:r><w:t>The body of the page.</w:t></w:r></w:p>';
  if (where === "misc") return [before, LINK, COMMENTED, after].join("");
  if (where !== "cell") return before + parasXml(where) + after;
  // The table: the left cell holds every cell paragraph, the others one short paragraph each.
  const tc = (x) => `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${x}</w:tc>`;
  const line = (t) => `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`;
  const b = (s) => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`;
  const tbl =
    `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map(b).join("")}</w:tblBorders></w:tblPr>` +
    `<w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>` +
    `<w:tr>${tc(parasXml("cell"))}${tc(line("Right cell."))}</w:tr><w:tr>${tc(line("Lower left."))}${tc(line("Lower right."))}</w:tr></w:tbl>`;
  return before + tbl + after;
}

const LINK = '<w:p><w:r><w:t xml:space="preserve">See </w:t></w:r><w:hyperlink r:id="rIdLink"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>the linked words</w:t></w:r></w:hyperlink><w:r><w:t xml:space="preserve"> for more.</w:t></w:r></w:p>';
const COMMENTED = '<w:p><w:r><w:t xml:space="preserve">A </w:t></w:r><w:commentRangeStart w:id="0"/><w:r><w:t>commented phrase</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r><w:r><w:t xml:space="preserve"> sits here.</w:t></w:r></w:p>';
export const MISC = { link: "See the linked words for more.", comment: "A commented phrase sits here." };

function documentXml(where) {
  const sect = '<w:sectPr><w:headerReference w:type="default" r:id="rIdH"/><w:footerReference w:type="default" r:id="rIdF"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1800" w:right="1440" w:bottom="1800" w:left="1440" w:header="500" w:footer="500" w:gutter="0"/></w:sectPr>';
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document ${NS}><w:body>${bodyOf(where)}${sect}</w:body></w:document>`;
}

/** A header or footer part: the where's paragraphs when it is that where, else one short line. */
const hf = (tag, where, own) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:${tag} ${NS}>${where === own ? parasXml(own) : `<w:p><w:r><w:t>The ${own} line.</w:t></w:r></w:p>`}</w:${tag}>`;

const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="SimSun" w:cs="Arial"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US" w:eastAsia="zh-CN" w:bidi="ar-SA"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="60"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:rPr><w:sz w:val="56"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:ind w:left="720"/></w:pPr></w:style><w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/></w:style><w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:basedOn w:val="DefaultParagraphFont"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style><w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style></w:styles>`;

const NUMBERING = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl><w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="o"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr></w:lvl><w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="▪"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="2160" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;

const COMMENTS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:comment w:id="0" w:author="Story Author" w:date="2026-01-01T00:00:00Z" w:initials="SA"><w:p><w:r><w:t>A comment that stays.</w:t></w:r></w:p></w:comment></w:comments>`;

const CT = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/><Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>`;

const RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`;

const DOC_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rIdN" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/><Relationship Id="rIdC" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/><Relationship Id="rIdH" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/><Relationship Id="rIdF" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/><Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>`;

/** The fixture's parts for one where (or "misc": the link and the comment), name -> XML text. */
export function parts(where) {
  return {
    "[Content_Types].xml": CT,
    "_rels/.rels": RELS,
    "word/document.xml": documentXml(where),
    "word/_rels/document.xml.rels": DOC_RELS,
    "word/styles.xml": STYLES,
    "word/numbering.xml": NUMBERING,
    "word/comments.xml": COMMENTS,
    "word/header1.xml": hf("hdr", where, "header"),
    "word/footer1.xml": hf("ftr", where, "footer"),
  };
}

/** The fixture for one where as .docx bytes. */
export async function buildFixture(where) {
  const zw = new ZipWriter(new BlobWriter("application/zip"));
  for (const [name, xml] of Object.entries(parts(where))) await zw.add(name, new TextReader(xml));
  return new Uint8Array(await (await zw.close()).arrayBuffer());
}
