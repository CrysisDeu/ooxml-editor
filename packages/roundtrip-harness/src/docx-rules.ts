/**
 * DOCX page-count rules for L8/L9 and the page range L10 may compare.
 *
 * Why a budget: a word-processing document repaginates. An edit that adds text
 * can add a page, so "same page count" is wrong as soon as the flow of text is
 * edited. But the change must stay in proportion to what was declared: a save
 * that loses half the document, or changes the count with no flow edit at all,
 * must still fail. The budget is
 *
 *   for each declared part in the body flow (document, footnotes, endnotes):
 *     1 + |delta w:p| + |delta w:tr| + |delta page breaks| + ceil(|delta text chars| / 500)
 *
 * (500 characters is far less than a page holds, so the bound is generous for
 * the edit and still small next to a real loss). Edits to parts that lay out
 * every page (styles, numbering, settings, theme, fonts, headers, footers)
 * cannot be bounded this way: any count is accepted, the file must convert,
 * and the detail says so. No flow part declared: the count must be equal.
 */
import { decodeXmlText, indexXml, type XmlElementSpan, type XmlIndex } from "@ooxml-editor/opc-patch";

export type FlowKind = "none" | "bounded" | "global";

export interface DocxBudget {
  kind: FlowKind;
  /** Largest allowed |saved pages - original pages| when kind is "bounded". */
  allowed: number;
  why: string;
  /** Text at the start of the first edited body paragraph, to find its page (L10). */
  needle: string | null;
}

const BODY = /^word\/(document|footnotes|endnotes)\.xml$/;
const GLOBAL = /^word\/(styles|numbering|settings|fontTable|header\d*|footer\d*)\.xml$|^word\/theme\//;
const CHARS_PER_PAGE_FLOOR = 500;

function decodeChars(s: string): string {
  return s.replace(/&(#x[0-9a-f]+|#\d+|amp|lt|gt|quot|apos);/gi, "x");
}

function stats(idx: XmlIndex) {
  let p = 0, tr = 0, brPage = 0, chars = 0;
  for (const e of idx.elements) {
    if (e.name === "w:p") p++;
    else if (e.name === "w:tr") tr++;
    else if (e.name === "w:br" && e.attributes["w:type"] === "page") brPage++;
    else if (e.name === "w:t" && !e.selfClosing) chars += decodeChars(idx.text.slice(e.contentStart, e.contentEnd)).length;
  }
  return { p, tr, brPage, chars };
}

/** Visible text of one w:p (its w:t contents), whitespace removed. */
function paraText(idx: XmlIndex, pIndex: number): string {
  const p = idx.elements[pIndex]!;
  let out = "";
  for (let j = pIndex + 1; j < idx.elements.length && idx.elements[j]!.start < p.end; j++) {
    const e = idx.elements[j]!;
    if (e.name === "w:t" && !e.selfClosing) out += idx.text.slice(e.contentStart, e.contentEnd);
  }
  return out.replace(/&amp;/g, "&").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/\s+/g, "");
}

/**
 * The page-finding needle: the first 12 visible characters of the first body
 * paragraph the save changed, or of the nearest earlier non-empty paragraph
 * (a repeated text found earlier only makes L10 compare fewer pages).
 */
function firstEditedNeedle(ot: string, st: string): string | null {
  let pos = 0;
  while (pos < ot.length && pos < st.length && ot[pos] === st[pos]) pos++;
  const oi = indexXml(ot);
  const paras = oi.elements.filter((e) => e.name === "w:p");
  // A paragraph added right after another starts at that one's end: the edit
  // begins in the paragraph before it (review 4, finding 14).
  let k = paras.findIndex((e) => e.end >= pos);
  if (k < 0) k = paras.length - 1;
  // A change before any text of paragraph k (a paragraph added after k-1 shares
  // k's leading tags) may as well start at the end of k-1: take k-1 (review 4, finding 14).
  if (k > 0 && !/<w:t[ >]/.test(ot.slice(paras[k]!.start, pos))) k--;
  // A float anchored in this paragraph or the one before can move with text
  // added after it (docx-081): find the page of the paragraph before the anchor,
  // so that page and the ones after it are not compared.
  // Review 11, finding 10: in a table whose column widths follow its content (no fixed layout),
  // an edit can widen a column and reflow every page of the table: start before the table.
  for (let e = oi.elements[paras[k]?.parent ?? -1], outer: XmlElementSpan | undefined; ; e = oi.elements[e.parent]) {
    if (e?.name === "w:tbl") outer = e;
    if (!e || e.parent < 0) {
      if (outer && !/<w:tblLayout\b[^>]*w:type="fixed"/.test(ot.slice(outer.start, oi.children(outer)[0]?.end ?? outer.start))) {
        const before = paras.findIndex((x) => x.start >= outer!.start);
        if (before >= 0) k = before - 1;
      }
      break;
    }
  }
  const floats = (i: number) => i >= 0 && ot.slice(paras[i]!.start, paras[i]!.end).includes("<wp:anchor");
  const anchor = floats(k) ? k : floats(k - 1) ? k - 1 : -1;
  if (anchor >= 0) k = anchor - 1;
  for (; k >= 0; k--) {
    const t = paraText(oi, paras[k]!.index);
    if (t) return t.slice(0, 12);
  }
  return null;
}

/** The bytes of each paragraph. */
function paragraphs(t: string): string[] {
  const idx = indexXml(t);
  return idx.elements.filter((e) => e.name === "w:p").map((e) => t.slice(e.start, e.end));
}

export function docxBudget(declaredParts: Set<string>, readPair: (part: string) => { o: Uint8Array | null; s: Uint8Array | null }): DocxBudget {
  const globalParts = [...declaredParts].filter((p) => GLOBAL.test(p));
  if (globalParts.length) return { kind: "global", allowed: Infinity, why: `layout-wide part edited (${globalParts.slice(0, 3).join(" ")})`, needle: null };
  const bodyParts = [...declaredParts].filter((p) => BODY.test(p));
  if (!bodyParts.length) return { kind: "none", allowed: 0, why: "no flow part edited", needle: null };
  let allowed = 0;
  const terms: string[] = [];
  let needle: string | null = null;
  for (const part of bodyParts) {
    const { o, s } = readPair(part);
    if (!o || !s) continue;
    const ot = decodeXmlText(o), st = decodeXmlText(s);
    // Review 11, finding 11: an edited paragraph that ends a section (its w:pPr holds a
    // w:sectPr) can move where every later section starts, as a layout-wide part does.
    const was = new Set(paragraphs(ot));
    if (paragraphs(st).some((p) => !was.has(p) && p.includes("<w:sectPr"))) return { kind: "global", allowed: Infinity, why: "a paragraph that ends a section was edited", needle: null };
    const a = stats(indexXml(ot)), b = stats(indexXml(st));
    const d = { p: Math.abs(b.p - a.p), tr: Math.abs(b.tr - a.tr), br: Math.abs(b.brPage - a.brPage), chars: Math.abs(b.chars - a.chars) };
    const n = 1 + d.p + d.tr + d.br + Math.ceil(d.chars / CHARS_PER_PAGE_FLOOR);
    allowed += n;
    terms.push(`${part.replace("word/", "")}: 1 + ${d.p} p + ${d.tr} tr + ${d.br} page breaks + ${d.chars} chars/${CHARS_PER_PAGE_FLOOR}`);
    if (part === "word/document.xml") needle = firstEditedNeedle(ot, st);
  }
  return { kind: "bounded", allowed, why: `budget ${allowed} (${terms.join("; ")})`, needle };
}

/** Does a page count change fit the budget? */
export function pagesFit(b: DocxBudget, before: number, after: number): boolean {
  if (after < 1) return false;
  if (b.kind === "none") return after === before;
  if (b.kind === "global") return true;
  return Math.abs(after - before) <= b.allowed;
}

/**
 * p-docx (POI integration/stress004.docx, a 124-page right-to-left document): a list turned off on
 * one paragraph left LibreOffice's page count as it was while the viewer's own count moved by 2.
 * When the save declares only paragraph or run properties of the document (`ppr:` / `rpr:` /
 * `pp:` / `rp:` keys, no text key, no other part) and LibreOffice prints the same number of
 * pages, L9 does not hold the viewer's count to the budget (L8 already holds LibreOffice's).
 */
export function viewerPagesFree(edits: readonly { part: string; changed?: string[] }[], loBefore: number | null, loAfter: number | null): boolean {
  if (loBefore === null || loAfter !== loBefore || !edits.length) return false;
  return edits.every((e) => e.part === "word/document.xml" && !!e.changed?.length && e.changed.every((k) => /^(ppr|rpr|pp:[a-zA-Z]+|rp:[a-zA-Z]+):(p:)?\+?\d+$/.test(k)));
}
