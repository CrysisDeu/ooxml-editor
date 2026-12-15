/**
 * Which names a save may add (review 9, findings 1-3 and 8; the class of r7 #1 and
 * r8 #1-3): an element is named by (namespace URI, local name) inside its parent's
 * (namespace URI, local name); an attribute by (namespace URI, local name) on its
 * element, and an unprefixed attribute is in no namespace. Every such name in the
 * saved part must either appear the same way (same URIs, same parent) in the original
 * part, or be one the editors themselves write (EDITOR_NAMES below), in a namespace the
 * original part already uses. Anything else
 * is reported with its name and parent. docs/lossless.md, L5, carries the same table.
 */
import type { XmlIndex } from "@ooxml-editor/opc-patch";
import { scopeAt, uriTable } from "./ns.js";

/** Spelling of a namespace in EDITOR_NAMES (Strict and Transitional alike; the URI check keeps them apart). */
const SPELL: Record<string, string> = {
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main": "x",
  "http://purl.oclc.org/ooxml/spreadsheetml/main": "x",
  "http://schemas.microsoft.com/office/excel/2006/2": "x", // Excel 2007 beta SpreadsheetML (POI sample-beta.xlsx)
  "http://schemas.openxmlformats.org/package/2006/relationships": "rel",
  "http://schemas.openxmlformats.org/package/2006/content-types": "ct",
  "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties": "ep",
  "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes": "vt",
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships": "r",
  "http://purl.oclc.org/ooxml/officeDocument/relationships": "r",
  "http://schemas.openxmlformats.org/drawingml/2006/main": "a",
  "http://purl.oclc.org/ooxml/drawingml/main": "a",
  "http://schemas.openxmlformats.org/presentationml/2006/main": "p",
  "http://purl.oclc.org/ooxml/presentationml/main": "p",
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main": "w",
  "http://purl.oclc.org/ooxml/wordprocessingml/main": "w",
  "http://schemas.microsoft.com/office/word/2010/wordml": "w14",
  "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing": "wp",
  "http://schemas.openxmlformats.org/drawingml/2006/picture": "pic",
  "http://schemas.microsoft.com/office/word/2012/wordml": "w15",
};
const spell = (u: string | null, local: string) => (u === null ? local : `${SPELL[u] ?? `{${u}}`}:${local}`);

/**
 * The names the editors write, as "parent/child" for an element and "element@attr" for an
 * attribute (an unprefixed attribute has no prefix here). Grouped by the editor that writes
 * them; each group names the file that writes it.
 */
export const EDITOR_NAMES: ReadonlySet<string> = new Set([
  // XLSX cells, rows, formulas, inline and shared strings (xlsx-editor/src/patch.ts, structural.ts, sheets.ts)
  "x:sheetData/x:row", "x:row/x:c", "x:c/x:v", "x:c/x:f", "x:c/x:is", "x:is/x:t", "x:sst/x:si", "x:si/x:t",
  "x:row@r", "x:row@spans", "x:c@r", "x:c@s", "x:c@t", "x:f@t", "x:f@ref", "x:f@si", "x:sst@count", "x:sst@uniqueCount",
  "x:worksheet/x:dimension", "x:dimension@ref",
  // XLSX workbook: calcPr, sheets, defined names (patch.ts, sheets.ts)
  "x:workbook/x:calcPr", "x:calcPr@fullCalcOnLoad", "x:sheets/x:sheet", "x:sheet@name", "x:sheet@sheetId", "x:sheet@r:id",
  "x:definedName@localSheetId",
  // XLSX styles: fonts, number formats, cell formats (styles.ts)
  "x:fonts/x:font", "x:font/x:b", "x:font/x:i", "x:fonts@count", "x:styleSheet/x:numFmts", "x:numFmts/x:numFmt",
  "x:numFmt@numFmtId", "x:numFmt@formatCode", "x:numFmts@count", "x:cellXfs/x:xf", "x:cellXfs@count",
  "x:xf@numFmtId", "x:xf@fontId", "x:xf@fillId", "x:xf@borderId", "x:xf@xfId", "x:xf@applyNumberFormat", "x:xf@applyFont", "x:xf@quotePrefix",
  "x:worksheetSource@sheet",
  // XLSX new sheet: the part a sheet add writes (sheets.ts), checked against the package's first worksheet (review 10, finding 3)
  "x:worksheet/x:sheetViews", "x:sheetViews/x:sheetView", "x:sheetView@workbookViewId", "x:worksheet/x:sheetFormatPr", "x:sheetFormatPr@defaultRowHeight", "x:worksheet/x:sheetData", "x:worksheet/x:pageMargins", "x:pageMargins@left", "x:pageMargins@right", "x:pageMargins@top", "x:pageMargins@bottom", "x:pageMargins@header", "x:pageMargins@footer",
  // XLSX f2: cell formatting: fonts, fills, borders, alignment (xlsx-editor/src/style-xml.ts, styles.ts)
  "x:font/x:u", "x:font/x:sz", "x:sz@val", "x:font/x:name", "x:name@val", "x:font/x:color", "x:color@rgb", "x:color@indexed", "x:fills/x:fill", "x:fill/x:patternFill", "x:patternFill@patternType", "x:patternFill/x:fgColor", "x:fgColor@rgb", "x:patternFill/x:bgColor", "x:bgColor@indexed", "x:fills@count", "x:borders/x:border", "x:border/x:left", "x:border/x:right", "x:border/x:top", "x:border/x:bottom", "x:border/x:start", "x:border/x:end", "x:left@style", "x:right@style", "x:top@style", "x:bottom@style", "x:start@style", "x:end@style", "x:left/x:color", "x:right/x:color", "x:top/x:color", "x:bottom/x:color", "x:start/x:color", "x:end/x:color", "x:borders@count", "x:xf@applyFill", "x:xf@applyBorder", "x:xf@applyAlignment", "x:xf/x:alignment", "x:alignment@horizontal", "x:alignment@vertical", "x:alignment@wrapText", "x:alignment@indent",
  // XLSX f2: columns, rows, merged cells, frozen panes (xlsx-editor/src/layout.ts)
  "x:worksheet/x:cols", "x:cols/x:col", "x:col@min", "x:col@max", "x:col@width", "x:col@customWidth", "x:col@hidden", "x:col@bestFit", "x:row@ht", "x:row@customHeight", "x:row@hidden", "x:worksheet/x:mergeCells", "x:mergeCells@count", "x:mergeCells/x:mergeCell", "x:mergeCell@ref", "x:sheetView/x:pane", "x:pane@xSplit", "x:pane@ySplit", "x:pane@topLeftCell", "x:pane@activePane", "x:pane@state", "x:sheetView/x:selection", "x:selection@pane", "x:selection@activeCell", "x:selection@sqref",
  // XLSX f2: auto filter and dropdown lists (xlsx-editor/src/data-tools.ts)
  "x:worksheet/x:autoFilter", "x:autoFilter@ref", "x:autoFilter/x:filterColumn", "x:filterColumn@colId", "x:filterColumn/x:filters", "x:filters@blank", "x:filters/x:filter", "x:filter@val", "x:worksheet/x:dataValidations", "x:dataValidations@count", "x:dataValidations/x:dataValidation", "x:dataValidation@type", "x:dataValidation@allowBlank", "x:dataValidation@showInputMessage", "x:dataValidation@showErrorMessage", "x:dataValidation@sqref", "x:dataValidation/x:formula1",
  // XLSX f2: cell notes: comments part, the sheet's legacyDrawing, a content type default (xlsx-editor/src/notes.ts)
  "x:worksheet/x:legacyDrawing", "x:legacyDrawing@r:id", "x:comments/x:authors", "x:authors/x:author", "x:comments/x:commentList", "x:commentList/x:comment", "x:comment@ref", "x:comment@authorId", "x:comment/x:text", "x:text/x:t", "ct:Types/ct:Default", "ct:Default@Extension", "ct:Default@ContentType",
  // Package: relationships, content types, app.xml titles (sheets.ts)
  "rel:Relationships/rel:Relationship", "rel:Relationship@Id", "rel:Relationship@Type", "rel:Relationship@Target",
  "ct:Types/ct:Override", "ct:Override@PartName", "ct:Override@ContentType",
  "vt:vector/vt:lpstr", "vt:vector@size",
  // DOCX runs, text, run and paragraph formatting, lists (docx-editor/src/para.ts, editor.ts, numbering.ts)
  "w:p/w:r", "w:r/w:t", "w:r/w:rPr", "w:r/w:tab", "w:r/w:br", "w:p/w:pPr", "w:rPr/w:b", "w:rPr/w:i", "w:rPr/w:u",
  "w:b@w:val", "w:i@w:val", "w:u@w:val", "w:pPr/w:numPr", "w:numPr/w:ilvl", "w:numPr/w:numId", "w:ilvl@w:val", "w:numId@w:val",
  "w:tc/w:p", "w:body/w:p",
  "w:numbering/w:abstractNum", "w:numbering/w:num", "w:abstractNum@w:abstractNumId", "w:num@w:numId", "w:num/w:abstractNumId", "w:abstractNumId@w:val",
  "w:abstractNum/w:multiLevelType", "w:multiLevelType@w:val", "w:abstractNum/w:lvl", "w:lvl@w:ilvl", "w:lvl/w:start", "w:start@w:val",
  "w:lvl/w:numFmt", "w:numFmt@w:val", "w:lvl/w:lvlText", "w:lvlText@w:val", "w:lvl/w:lvlJc", "w:lvlJc@w:val", "w:lvl/w:pPr", "w:pPr/w:ind",
  "w:ind@w:left", "w:ind@w:hanging",
  // DOCX paragraph and character formatting, f3 (docx-editor/src/format.ts)
  "w:pPr/w:pStyle", "w:pStyle@w:val", "w:pPr/w:jc", "w:jc@w:val", "w:pPr/w:spacing", "w:spacing@w:before", "w:spacing@w:after",
  "w:spacing@w:line", "w:spacing@w:lineRule", "w:ind@w:right", "w:ind@w:firstLine", "w:ind@w:start", "w:ind@w:end",
  "w:rPr/w:rFonts", "w:rFonts@w:ascii", "w:rFonts@w:hAnsi", "w:rFonts@w:eastAsia", "w:rFonts@w:cs", "w:rPr/w:sz", "w:sz@w:val",
  "w:rPr/w:szCs", "w:szCs@w:val", "w:rPr/w:color", "w:color@w:val", "w:rPr/w:highlight", "w:highlight@w:val",
  "w:br@w:type",
  // DOCX tracked changes, f3 (docx-editor/src/track.ts)
  "w:p/w:ins", "w:p/w:del", "w:hyperlink/w:ins", "w:hyperlink/w:del", "w:ins/w:r", "w:del/w:r", "w:r/w:delText", "w:ins@w:id", "w:ins@w:author", "w:ins@w:date", "w:del@w:id", "w:del@w:author", "w:del@w:date", "w:rPr/w:rPrChange", "w:rPrChange@w:id", "w:rPrChange@w:author", "w:rPrChange@w:date", "w:rPrChange/w:rPr", "w:pPr/w:pPrChange", "w:pPrChange@w:id", "w:pPrChange@w:author", "w:pPrChange@w:date", "w:pPrChange/w:pPr", "w:pPr/w:rPr", "w:rPr/w:ins", "w:rPr/w:del",
  // DOCX comments, f3 (docx-editor/src/comments.ts)
  "w:p/w:commentRangeStart", "w:p/w:commentRangeEnd", "w:commentRangeStart@w:id", "w:commentRangeEnd@w:id", "w:r/w:commentReference", "w:commentReference@w:id", "w:rPr/w:rStyle", "w:rStyle@w:val", "w:comments/w:comment", "w:comment@w:id", "w:comment@w:author", "w:comment@w:date", "w:comment@w:initials", "w:comment/w:p", "w:r/w:annotationRef", "w:p@w14:paraId", "w:p@w14:textId", "w15:commentsEx/w15:commentEx", "w15:commentEx@w15:paraId", "w15:commentEx@w15:paraIdParent", "w15:commentEx@w15:done",
  // DOCX hyperlinks, f3 (docx-editor/src/links.ts)
  "w:p/w:hyperlink", "w:hyperlink@r:id", "w:hyperlink@w:history", "w:hyperlink/w:r", "rel:Relationship@TargetMode",
  // DOCX tables, f3 (docx-editor/src/table.ts)
  "w:body/w:tbl", "w:tbl/w:tblPr", "w:tblPr/w:tblW", "w:tblW@w:w", "w:tblW@w:type", "w:tblPr/w:tblBorders", "w:tblBorders/w:top", "w:top@w:val", "w:top@w:sz", "w:top@w:space", "w:top@w:color", "w:tblBorders/w:left", "w:left@w:val", "w:left@w:sz", "w:left@w:space", "w:left@w:color", "w:tblBorders/w:bottom", "w:bottom@w:val", "w:bottom@w:sz", "w:bottom@w:space", "w:bottom@w:color", "w:tblBorders/w:right", "w:right@w:val", "w:right@w:sz", "w:right@w:space", "w:right@w:color", "w:tblBorders/w:insideH", "w:insideH@w:val", "w:insideH@w:sz", "w:insideH@w:space", "w:insideH@w:color", "w:tblBorders/w:insideV", "w:insideV@w:val", "w:insideV@w:sz", "w:insideV@w:space", "w:insideV@w:color", "w:tblPr/w:tblLayout", "w:tblLayout@w:type", "w:tbl/w:tblGrid", "w:tblGrid/w:gridCol", "w:gridCol@w:w", "w:tbl/w:tr", "w:tr/w:tc", "w:tc/w:tcPr", "w:tcPr/w:tcW", "w:tcW@w:w", "w:tcW@w:type", "w:tcPr/w:gridSpan", "w:gridSpan@w:val",
  // DOCX pictures, f3 (docx-editor/src/images.ts)
  "w:r/w:drawing", "w:drawing/wp:inline", "wp:inline@distT", "wp:inline@distB", "wp:inline@distL", "wp:inline@distR", "wp:inline/wp:extent", "wp:extent@cx", "wp:extent@cy", "wp:inline/wp:docPr", "wp:docPr@id", "wp:docPr@name", "wp:docPr@descr", "wp:inline/a:graphic", "a:graphic/a:graphicData", "a:graphicData@uri", "a:graphicData/pic:pic", "pic:pic/pic:nvPicPr", "pic:nvPicPr/pic:cNvPr", "pic:cNvPr@id", "pic:cNvPr@name", "pic:nvPicPr/pic:cNvPicPr", "pic:pic/pic:blipFill", "pic:blipFill/a:blip", "a:blip@r:embed", "pic:blipFill/a:stretch", "a:stretch/a:fillRect", "pic:pic/pic:spPr", "pic:spPr/a:xfrm", "pic:spPr/a:prstGeom", "ct:Types/ct:Default", "ct:Default@Extension", "ct:Default@ContentType",
  // DOCX footnotes, f3 (docx-editor/src/notes.ts)
  "w:footnotes/w:footnote", "w:footnote@w:id", "w:footnote@w:type", "w:footnote/w:p", "w:r/w:footnoteRef", "w:r/w:footnoteReference", "w:footnoteReference@w:id", "w:rPr/w:vertAlign", "w:vertAlign@w:val", "w:r/w:separator", "w:r/w:continuationSeparator",
  // PPTX text and text boxes (pptx-editor/src/txbody.ts, geometry.ts)
  "a:p/a:r", "a:r/a:rPr", "a:r/a:t", "a:p/a:br", "a:br/a:rPr", "a:p/a:endParaRPr", "a:p/a:pPr", "a:txBody/a:p", "p:txBody/a:p",
  "a:tc/a:txBody", "a:txBody/a:bodyPr", "a:txBody/a:lstStyle", "p:txBody/a:bodyPr", "p:txBody/a:lstStyle",
  "p:spTree/p:sp", "p:sp/p:nvSpPr", "p:nvSpPr/p:cNvPr", "p:cNvPr@id", "p:cNvPr@name", "p:nvSpPr/p:cNvSpPr", "p:cNvSpPr@txBox",
  "p:nvSpPr/p:nvPr", "p:sp/p:spPr", "p:spPr/a:xfrm", "a:xfrm/a:off", "a:off@x", "a:off@y", "a:xfrm/a:ext", "a:ext@cx", "a:ext@cy",
  "p:spPr/a:prstGeom", "a:prstGeom@prst", "a:prstGeom/a:avLst", "p:spPr/a:noFill", "p:sp/p:txBody",
  "a:bodyPr@wrap", "a:bodyPr@rtlCol", "a:bodyPr/a:spAutoFit", "a:endParaRPr@lang", "a:rPr@lang",
  // PPTX text format buttons (pptx-editor/src/format.ts)
  "a:rPr@b", "a:rPr@i", "a:rPr@u", "a:rPr@sz", "a:endParaRPr@b", "a:endParaRPr@i", "a:endParaRPr@u", "a:endParaRPr@sz", "a:rPr/a:solidFill", "a:solidFill/a:srgbClr", "a:srgbClr@val",
  "a:pPr@algn", "a:pPr@marL", "a:pPr@indent", "a:pPr/a:lnSpc", "a:lnSpc/a:spcPct", "a:spcPct@val", "a:pPr/a:buNone",
  "a:pPr/a:buFont", "a:buFont@typeface", "a:pPr/a:buChar", "a:buChar@char", "a:pPr/a:buAutoNum", "a:buAutoNum@type",
  // PPTX basic shapes, lines, pictures (pptx-editor/src/shapes.ts)
  "p:spTree/p:cxnSp", "p:cxnSp/p:nvCxnSpPr", "p:nvCxnSpPr/p:cNvPr", "p:nvCxnSpPr/p:cNvCxnSpPr", "p:nvCxnSpPr/p:nvPr", "p:cxnSp/p:spPr",
  "p:spPr/a:solidFill", "p:spPr/a:ln", "a:ln@w", "a:ln/a:solidFill", "a:ln/a:tailEnd", "a:tailEnd@type", "a:bodyPr@anchor",
  "p:spTree/p:pic", "p:pic/p:nvPicPr", "p:nvPicPr/p:cNvPr", "p:cNvPr@descr", "p:nvPicPr/p:cNvPicPr", "p:cNvPicPr/a:picLocks",
  "a:picLocks@noChangeAspect", "p:nvPicPr/p:nvPr", "p:pic/p:blipFill", "p:blipFill/a:blip", "a:blip@r:embed", "p:blipFill/a:stretch",
  "a:stretch/a:fillRect", "p:pic/p:spPr",
  // PPTX slides: presentation.xml list and a new slide from a layout (pptx-editor/src/slides.ts)
  "p:sldIdLst/p:sldId", "p:sldId@id", "p:sldId@r:id", "p:presentation/p:sldIdLst",
  "p:sld/p:cSld", "p:cSld/p:spTree", "p:spTree/p:nvGrpSpPr", "p:nvGrpSpPr/p:cNvPr", "p:nvGrpSpPr/p:cNvGrpSpPr", "p:nvGrpSpPr/p:nvPr",
  "p:spTree/p:grpSpPr", "p:grpSpPr/a:xfrm", "a:xfrm/a:chOff", "a:chOff@x", "a:chOff@y", "a:xfrm/a:chExt", "a:chExt@cx", "a:chExt@cy",
  "p:cNvSpPr/a:spLocks", "a:spLocks@noGrp", "p:nvPr/p:ph", "p:ph@type", "p:ph@idx", "p:ph@orient", "p:ph@sz",
  "p:sld/p:clrMapOvr", "p:clrMapOvr/a:masterClrMapping",
  "rel:Relationship@TargetMode",
]);

/** The run properties of DrawingML are one list wherever they sit (a run, a paragraph's end, a line break). */
const PARENT_ALIAS: Record<string, string> = { "a:endParaRPr": "a:rPr" };

interface Names {
  /** Raw keys: "el parentUri parentLocal|uri local" and "at elUri elLocal|uri local". */
  raw: Set<string>;
  elUris: Set<string>;
  atUris: Set<string>;
}

type Name = { raw: string; alt?: string; spelled: string; uri: string | null; el: boolean; parentUri?: string | null };
// A run's properties and a paragraph's end properties copy into each other (txbody.ts toRPr / toEndPara).
const RAW_ALIAS: Record<string, string> = { endParaRPr: "rPr", rPr: "endParaRPr" };

function names(idx: XmlIndex): { names: Names; list: Name[] } {
  const { uri } = uriTable(idx);
  const raw = new Set<string>(), elUris = new Set<string>(), atUris = new Set<string>();
  const list: Name[] = [];
  const local = (n: string) => n.slice(n.indexOf(":") + 1);
  for (const e of idx.elements) {
    const u = uri[e.index] ?? null;
    const par = idx.elements[e.parent];
    if (u !== null) elUris.add(u);
    // Review 10, finding 9: a namespace the part declares counts as one it uses (an empty
    // <sheets> under a root that declares xmlns:r still takes a new sheet's r:id).
    for (const [k, v] of Object.entries(e.attributes)) if (k.startsWith("xmlns:")) (elUris.add(v), atUris.add(v));
    if (par) {
      const pu = uri[par.index] ?? null;
      const ps = spell(pu, local(par.name));
      const r = `el ${pu} ${local(par.name)}|${u} ${local(e.name)}`;
      raw.add(r);
      const al = RAW_ALIAS[local(par.name)] && pu && SPELL[pu] === "a" ? `el ${pu} ${RAW_ALIAS[local(par.name)]}|${u} ${local(e.name)}` : undefined;
      list.push({ raw: r, alt: al, spelled: `${PARENT_ALIAS[ps] ?? ps}/${spell(u, local(e.name))}`, uri: u, el: true, parentUri: pu });
    }
    const attrs = Object.keys(e.attributes).filter((k) => k !== "xmlns" && !k.startsWith("xmlns:") && !k.startsWith("xml:"));
    if (!attrs.length) continue;
    const sc = attrs.some((k) => k.includes(":")) ? scopeAt(idx, e) : undefined;
    for (const k of attrs) {
      const au = k.includes(":") ? sc!.get(k.slice(0, k.indexOf(":"))) ?? null : null;
      if (au !== null) atUris.add(au);
      const r = `at ${u} ${local(e.name)}|${au} ${local(k)}`;
      raw.add(r);
      const al = RAW_ALIAS[local(e.name)] && u && SPELL[u] === "a" ? `at ${u} ${RAW_ALIAS[local(e.name)]}|${au} ${local(k)}` : undefined;
      list.push({ raw: r, alt: al, spelled: `${spell(u, local(e.name))}@${au === null ? local(k) : spell(au, local(k))}`, uri: au, el: false });
    }
  }
  return { names: { raw, elUris, atUris }, list };
}

/**
 * Names of the saved part that neither the original part has (same URIs, same parent)
 * nor the editors write, each as "parent/child (uri)" or "element@attr (uri)".
 */
export function unknownNames(orig: XmlIndex, saved: XmlIndex, keyedUris: ReadonlySet<string> = new Set()): string[] {
  const o = names(orig).names;
  const out = new Set<string>();
  for (const n of names(saved).list) {
    if (o.raw.has(n.raw) || (n.alt && o.raw.has(n.alt))) continue;
    // Review 10, finding 4: an element from the table is in its parent's namespace when both
    // spell alike (a Transitional x:c under a Strict x:row is not one the editors write).
    const mixed = n.el && n.uri !== null && n.parentUri != null && n.uri !== n.parentUri && SPELL[n.uri] !== undefined && SPELL[n.uri] === SPELL[n.parentUri];
    // keyedUris: namespaces a declared f3 key brings (link:, drawing:; roundtrip-harness docx-features.ts keyedNamespaces).
    const known = !mixed && EDITOR_NAMES.has(n.spelled) && (n.uri === null ? !n.el : o.elUris.has(n.uri) || (!n.el && o.atUris.has(n.uri)) || keyedUris.has(n.uri));
    if (!known) out.add(`${n.spelled}${n.uri ? ` (${n.uri})` : n.el ? " (no namespace)" : ""}`);
  }
  return [...out];
}
