/**
 * One <w:p>, read from its own source text, and the edits on it.
 *
 * Every edit returns new source for the paragraph. Nothing is re-serialized:
 * the output is the input with ranges replaced, so a run's <w:rPr>, a
 * paragraph's <w:pPr> and everything we do not understand stay byte for byte.
 *
 * Visible text follows the viewer's model text (spike HANDOVER, question 2):
 * w:t, w:tab/w:ptab as "\t", w:noBreakHyphen as U+2011, w:sym as U+FFFC;
 * deleted runs, field codes and hidden runs show nothing. Offsets are UTF-16
 * indices into that text.
 */
import { indexXml, type XmlElementSpan, type XmlIndex } from "@ooxml-editor/opc-patch";
import { escapeXmlText } from "./xml-text.js";

export interface Seg {
  kind: "text" | "atom";
  off: number;
  len: number;
  /** The w:t, or the atom element (w:tab, ...). */
  el: XmlElementSpan;
  run: XmlElementSpan;
  /** Wrappers between the w:p and the run, outermost first. */
  wrappers: XmlElementSpan[];
  /** Text segments: source offset of each character, plus one for the end. */
  raw: number[];
  text: string;
  /** Why typing here is refused (field result, ruby...), or null. */
  noType: string | null;
  /** Why a paragraph split here is refused, or null. */
  noSplit: string | null;
  /** Open complex fields right after this segment. */
  fieldDepthAfter: number;
}

export interface Para {
  src: string;
  idx: XmlIndex;
  p: XmlElementSpan;
  pPr: XmlElementSpan | null;
  segs: Seg[];
  text: string;
  /** w:br elements with their type and the text offset they sit at. */
  brs: { type: string; at: number; el: XmlElementSpan }[];
  /** Empty w:t elements (left by a delete) where typing can go, keeping that run's w:rPr. */
  emptyTs: { el: XmlElementSpan; at: number; noType: string | null }[];
}

export class EditRefused extends Error {}

/** Wrappers a split may cut in two: they carry no properties child. */
const SPLITTABLE = new Set(["w:hyperlink", "w:dir", "w:bdo"]);
const WRAPPERS = new Set(["w:hyperlink", "w:sdt", "w:sdtContent", "w:smartTag", "w:customXml", "w:ins", "w:moveTo", "w:fldSimple", "w:dir", "w:bdo"]);
const SKIP = new Set(["w:pPr", "w:del", "w:moveFrom", "w:sdtPr", "w:sdtEndPr", "w:smartTagPr", "w:customXmlPr"]);
const ATOMS: Record<string, string> = { "w:tab": "\t", "w:ptab": "\t", "w:noBreakHyphen": "\u2011", "w:sym": "\uFFFC" };

export function parsePara(src: string): Para {
  const idx = indexXml(src);
  const p = idx.elements[0];
  if (!p || p.name !== "w:p") throw new Error("not a w:p");
  const segs: Seg[] = [];
  const brs: Para["brs"] = [];
  const emptyTs: Para["emptyTs"] = [];
  let text = "";
  let pPr: XmlElementSpan | null = null;
  const fields: ("code" | "result")[] = [];
  const inCode = () => fields.includes("code");

  const visit = (el: XmlElementSpan, wrappers: XmlElementSpan[], lock: string | null) => {
    for (const c of idx.children(el)) {
      const n = c.name;
      if (n === "w:pPr" && el === p) {
        pPr = c;
        continue;
      }
      if (SKIP.has(n)) continue;
      if (n === "w:r") {
        run(c, wrappers, lock);
        continue;
      }
      if (n === "w:ruby") {
        const base = idx.children(c).find((x) => x.name === "w:rubyBase");
        if (base) visit(base, [...wrappers, c, base], "ruby text");
        continue;
      }
      if (WRAPPERS.has(n)) visit(c, [...wrappers, c], n === "w:fldSimple" ? "field result" : n === "w:ins" || n === "w:moveTo" ? "tracked insertion" : lock);
    }
  };
  const run = (r: XmlElementSpan, wrappers: XmlElementSpan[], lock: string | null) => {
    const kids = idx.children(r);
    const rPr = kids.find((k) => k.name === "w:rPr");
    const vanish = rPr ? idx.children(rPr).some((k) => k.name === "w:vanish" && !/^(0|false|off)$/.test(k.attributes["w:val"] ?? "")) : false;
    const split = wrappers.find((w) => !SPLITTABLE.has(w.name));
    for (const t of kids) {
      if (t.name === "w:fldChar") {
        const ty = t.attributes["w:fldCharType"];
        if (ty === "begin") fields.push("code");
        else if (ty === "separate" && fields.length) fields[fields.length - 1] = "result";
        else if (ty === "end") fields.pop();
        continue;
      }
      if (inCode() || vanish) continue;
      // Ruby inside a run (CT_R allows w:ruby; Word writes it there: POI stress019.docx): its base
      // text is drawn and read-only, as for a ruby directly in the paragraph.
      if (t.name === "w:ruby") {
        const base = idx.children(t).find((x) => x.name === "w:rubyBase");
        if (base) visit(base, [...wrappers, t, base], "ruby text");
        continue;
      }
      const fieldLock = fields.length ? "field result" : null;
      const noType = lock ?? fieldLock;
      const noSplit = noType ?? (split ? split.name : null);
      if (t.name === "w:t") {
        const { chars, raw } = decodeWithOffsets(src, t);
        if (!chars) {
          emptyTs.push({ el: t, at: text.length, noType });
          continue;
        }
        segs.push({ kind: "text", off: text.length, len: chars.length, el: t, run: r, wrappers, raw, text: chars, noType, noSplit, fieldDepthAfter: fields.length });
        text += chars;
      } else if (ATOMS[t.name]) {
        const ch = ATOMS[t.name]!;
        segs.push({ kind: "atom", off: text.length, len: 1, el: t, run: r, wrappers, raw: [], text: ch, noType, noSplit, fieldDepthAfter: fields.length });
        text += ch;
      } else if (t.name === "w:br") brs.push({ type: t.attributes["w:type"] ?? "textWrapping", at: text.length, el: t });
    }
  };
  visit(p, [], null);
  return { src, idx, p, pPr, segs, text, brs, emptyTs };
}

/** Decoded content of a w:t, with the source offset of every UTF-16 unit. */
function decodeWithOffsets(src: string, t: XmlElementSpan): { chars: string; raw: number[] } {
  let chars = "";
  const raw: number[] = [];
  let i = t.contentStart;
  while (i < t.contentEnd) {
    if (src[i] === "&") {
      const semi = src.indexOf(";", i);
      const ent = src.slice(i + 1, semi);
      let ch: string;
      if (ent[0] === "#") ch = String.fromCodePoint(ent[1] === "x" ? parseInt(ent.slice(2), 16) : parseInt(ent.slice(1), 10));
      else ch = ({ amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" } as Record<string, string>)[ent] ?? "";
      for (let k = 0; k < ch.length; k++) raw.push(i);
      chars += ch;
      i = semi + 1;
    } else if (src.startsWith("<![CDATA[", i)) {
      const end = src.indexOf("]]>", i);
      for (let k = i + 9; k < end; k++) {
        raw.push(k);
        chars += src[k];
      }
      i = end + 3;
    } else {
      raw.push(i);
      chars += src[i];
      i++;
    }
  }
  raw.push(t.contentEnd);
  return { chars, raw };
}

interface Edit {
  start: number;
  end: number;
  insert: string;
}

function apply(src: string, edits: Edit[]): string {
  let out = src;
  for (const e of [...edits].sort((a, b) => b.start - a.start)) out = out.slice(0, e.start) + e.insert + out.slice(e.end);
  return out;
}

const PRESERVE = ' xml:space="preserve"';
/** The start tag of a w:t, with xml:space="preserve" when the content needs it. */
function tTag(src: string, t: XmlElementSpan, content: string): string {
  let tag = t.selfClosing ? src.slice(t.start, t.end).replace(/\s*\/>$/, ">") : src.slice(t.start, t.contentStart);
  if (/^\s|\s$|\s\s|\t/.test(content) && !/\sxml:space\s*=/.test(tag)) tag = tag.slice(0, -1) + PRESERVE + ">";
  return tag;
}

/** XML for text inside a w:t: a tab becomes a w:tab between two w:t pieces. Newlines are the caller's (paragraph split). */
export function textInsideT(text: string): string {
  return text
    .split("\t")
    .map(escapeXmlText)
    .join(`</w:t><w:tab/><w:t${PRESERVE}>`);
}

function runContent(text: string): string {
  return `<w:t${PRESERVE}>${textInsideT(text)}</w:t>`.replace(/<w:t xml:space="preserve"><\/w:t>/g, "");
}

export function rPrOf(para: Para, run: XmlElementSpan): string {
  const rPr = para.idx.children(run).find((k) => k.name === "w:rPr");
  return rPr ? para.src.slice(rPr.start, rPr.end) : "";
}

/** The paragraph mark's w:rPr, as a run w:rPr (revision marks of the mark dropped). */
export function markRPr(para: Para): string {
  const rPr = para.pPr ? para.idx.children(para.pPr).find((k) => k.name === "w:rPr") : undefined;
  if (!rPr) return "";
  const drop = para.idx.children(rPr).filter((k) => /^w:(ins|del|moveFrom|moveTo)$/.test(k.name));
  let s = para.src.slice(rPr.start, rPr.end);
  for (const d of [...drop].reverse()) s = s.slice(0, d.start - rPr.start) + s.slice(d.end - rPr.start);
  return s;
}

/** Where content goes in an empty paragraph, and the paragraph's start/end tags. */
function bodyInsertPoint(para: Para): { at: number; open: string; close: string } {
  const { p, src } = para;
  if (p.selfClosing) return { at: p.end, open: src.slice(p.start, p.end).replace(/\s*\/>$/, ">"), close: "</w:p>" };
  return { at: para.pPr ? para.pPr.end : p.contentStart, open: "", close: "" };
}

/** Insert text at offset `o`. Returns the new paragraph source. */
export function insertText(para: Para, o: number, text: string): string {
  text = text.replace(/[\r\n]/g, "");
  if (!text) return para.src;
  const { segs, src } = para;
  // Review 11, finding 12: at the end of a paragraph that ends with a whole field (a FORMDROPDOWN
  // with no result text), the text goes after the field, where Word puts the caret.
  const total = Math.max(0, ...segs.map((x) => x.off + x.len));
  if (o === total) {
    const last = [...segs].reverse().find((x) => x.off + x.len === o);
    const ends = para.idx.elements.filter((e) => e.name === "w:fldChar" && e.attributes["w:fldCharType"] === "end" && e.start > (last?.run.end ?? para.p.start) && e.end < para.p.end);
    const endRun = ends.length ? para.idx.elements[ends[ends.length - 1]!.parent] : undefined;
    if (endRun?.name === "w:r" && (!last || last.fieldDepthAfter === 0)) return apply(src, [{ start: endRun.end, end: endRun.end, insert: `<w:r>${last ? rPrOf(para, last.run) : markRPr(para)}${runContent(text)}</w:r>` }]);
  }
  const ed = segs.filter((s) => s.kind === "text" && !s.noType);
  const s = ed.find((x) => x.off < o && o < x.off + x.len) ?? ed.find((x) => x.off + x.len === o) ?? ed.find((x) => x.off === o);
  if (s) {
    const at = s.raw[o - s.off]!;
    const content = src.slice(s.el.contentStart, at) + textInsideT(text) + src.slice(at, s.el.contentEnd);
    const decoded = (s.text.slice(0, o - s.off) + text + s.text.slice(o - s.off)).replace(/\t/g, "");
    return apply(src, [{ start: s.el.start, end: s.el.end, insert: tTag(src, s.el, decoded) + content + "</w:t>" }]);
  }
  // An emptied w:t here (a selection was typed over): its run keeps its format.
  const hole = para.emptyTs.find((x) => x.at === o && !x.noType);
  if (hole) return apply(src, [{ start: hole.el.start, end: hole.el.end, insert: tTag(src, hole.el, text) + textInsideT(text) + "</w:t>" }]);
  // No text run here: a new run next to a neighbour, copying its w:rPr verbatim.
  const left = [...segs].reverse().find((x) => x.off + x.len === o && !x.noType && x.fieldDepthAfter === 0);
  const right = segs.find((x) => x.off === o && !x.noType);
  if (left) return apply(src, [{ start: left.run.end, end: left.run.end, insert: `<w:r>${rPrOf(para, left.run)}${runContent(text)}</w:r>` }]);
  if (right) return apply(src, [{ start: right.run.start, end: right.run.start, insert: `<w:r>${rPrOf(para, right.run)}${runContent(text)}</w:r>` }]);
  if (segs.some((x) => x.off <= o && o <= x.off + x.len)) throw new EditRefused(`cannot type inside a ${segs.find((x) => x.noType)?.noType ?? "locked run"}`);
  // Empty paragraph: the new run takes the paragraph mark's properties. A paragraph with no text
  // but a run (a picture or chart only: POI 61745.docx) gives the typed text that run's look, as
  // Word does at the start of a paragraph.
  const b = bodyInsertPoint(para);
  const first = para.idx.children(para.p).find((k) => k.name === "w:r" && k.start >= b.at && !/<w:vanish(?![^>]*w:val="(0|false|off)")/.test(rPrOf(para, k)));
  const r = `<w:r>${first ? rPrOf(para, first) : markRPr(para)}${runContent(text)}</w:r>`;
  return b.open ? b.open + r + b.close : apply(src, [{ start: b.at, end: b.at, insert: r }]);
}

/** Delete visible text [a, b) inside the paragraph. */
export function deleteRange(para: Para, a: number, b: number, may: (s: Seg) => boolean = (s) => !s.noType, part?: "first" | "last"): string {
  if (a >= b) return para.src;
  const { src } = para;
  const edits: Edit[] = [];
  for (const s of para.segs) {
    const lo = Math.max(a, s.off), hi = Math.min(b, s.off + s.len);
    if (lo >= hi) continue;
    if (!may(s)) throw new EditRefused(`cannot delete inside a ${s.noType}`);
    if (s.kind === "atom") {
      edits.push({ start: s.el.start, end: s.el.end, insert: "" });
      continue;
    }
    const content = src.slice(s.el.contentStart, s.raw[lo - s.off]) + src.slice(s.raw[hi - s.off], s.el.contentEnd);
    const decoded = s.text.slice(0, lo - s.off) + s.text.slice(hi - s.off);
    edits.push({ start: s.el.start, end: s.el.end, insert: tTag(src, s.el, decoded) + content + "</w:t>" });
  }
  // A line break inside the selection goes with it (the r17 input-path property test found it kept).
  // In a delete over paragraphs (`part`), a break at the paragraph's end (first part) or start (last part) goes too.
  const inside = (at: number) => (part === "first" ? a < at && at <= b : part === "last" ? a <= at && at < b : a < at && at < b);
  for (const br of para.brs) if (inside(br.at)) edits.push({ start: br.el.start, end: br.el.end, insert: "" });
  return apply(src, edits);
}

/**
 * Remove the w:t a delete emptied and the runs left with nothing but their
 * properties, when two paragraphs are joined (review 5, finding 16). Only
 * those: a run with a tab, break, drawing or field character stays. A delete
 * inside one paragraph keeps its empty run, so typed text keeps its format.
 */
export function dropEmptyRuns(src: string): string {
  return src.replace(/<w:t(?:\s[^>]*)?><\/w:t>/g, "").replace(/<w:r(?:\s[^>]*)?>(?:<w:rPr\/>|<w:rPr(?:\s[^>]*)?>(?:(?!<\/w:rPr>)[\s\S])*<\/w:rPr>)?<\/w:r>/g, "");
}

// Under any prefix (docx2python binds the 2010 namespace to wp14:: a19 sweep); only w14 has these names on w:p.
const stripIds = (tag: string) => tag.replace(/\s+[\w.-]+:(paraId|textId)\s*=\s*("[^"]*"|'[^']*')/g, "");

function closeTag(e: XmlElementSpan): string {
  return `</${e.name}>`;
}

function hasSectPr(para: Para): boolean {
  return !!para.pPr && para.idx.children(para.pPr).some((k) => k.name === "w:sectPr");
}

/** The paragraph's w:pPr without a w:sectPr (a section break stays on the last half). */
function pPrWithoutSect(para: Para): { full: string; noSect: string } {
  if (!para.pPr) return { full: "", noSect: "" };
  const full = para.src.slice(para.pPr.start, para.pPr.end);
  const sect = para.idx.children(para.pPr).find((k) => k.name === "w:sectPr");
  return { full, noSect: sect ? full.slice(0, sect.start - para.pPr.start) + full.slice(sect.end - para.pPr.start) : full };
}

/**
 * Split the paragraph at offset `o` (Enter). Both halves keep the w:pPr
 * verbatim, except that a w:sectPr stays only on the second half. The new
 * second paragraph drops w14:paraId / w14:textId so ids stay unique.
 */
export function splitAt(para: Para, o: number): [string, string] {
  const { src, p } = para;
  const pPr = pPrWithoutSect(para);
  const firstPPr = (s: string) => (para.pPr && pPr.full !== pPr.noSect ? s.slice(0, para.pPr.start) + pPr.noSect + s.slice(para.pPr.end) : s);
  const openP = stripIds(p.selfClosing ? src.slice(p.start, p.end).replace(/\s*\/>$/, ">") : src.slice(p.start, p.contentStart));
  if (p.selfClosing) return [src, openP + "</w:p>"];

  const inside = para.segs.find((s) => s.kind === "text" && s.off < o && o < s.off + s.len);
  let point: number;
  let chain: XmlElementSpan[];
  let tFix: { el: XmlElementSpan; tag: string } | null = null;
  // Enter at the paragraph's end: the new paragraph gets an empty run in the format at the split, so what is typed
  // there goes on in that format (the r17 input-path property test: bold text, Enter, typing was not bold).
  let carry = "";
  if (inside) {
    if (inside.noSplit) throw new EditRefused(`cannot split a paragraph inside a ${inside.noSplit}`);
    point = inside.raw[o - inside.off]!;
    chain = [...inside.wrappers, inside.run, inside.el];
    tFix = { el: inside.el, tag: tTag(src, inside.el, " x ") };
  } else {
    const left = [...para.segs].reverse().find((s) => s.off + s.len === o);
    if (!left) {
      point = para.pPr ? para.pPr.end : p.contentStart;
      chain = [];
    } else {
      if (left.fieldDepthAfter > 0) throw new EditRefused("cannot split a paragraph inside a field");
      // Climb to the highest element that ends at this offset, so no empty halves are made.
      let el: XmlElementSpan = left.el;
      const up = [...left.wrappers, left.run];
      while (up.length && lastOffset(para, up[up.length - 1]!) === o) el = up.pop()!;
      if (up.some((w) => w.name !== "w:r" && !SPLITTABLE.has(w.name))) throw new EditRefused(`cannot split a paragraph inside a ${up.find((w) => w.name !== "w:r" && !SPLITTABLE.has(w.name))!.name}`);
      point = el.end;
      chain = up;
      if (o === para.text.length) {
        const rPr = rPrOf(para, left.run);
        if (rPr) carry = `<w:r>${rPr}<w:t></w:t></w:r>`;
      }
    }
  }
  const opens = chain.map((e) => {
    if (e.name === "w:t") return tTag(src, e, " x ");
    const tag = src.slice(e.start, e.contentStart);
    return e.name === "w:r" ? tag + rPrOf(para, e) : tag;
  });
  const closes = [...chain].reverse().map(closeTag).join("");
  let left = src.slice(0, point) + closes + "</w:p>";
  if (tFix) left = left.slice(0, tFix.el.start) + tFix.tag + left.slice(tFix.el.contentStart);
  left = firstPPr(left);
  // Review 8, finding 12: the original paragraph mark (and its tracked w:ins / w:del, with
  // their w:id) stays with the right half, which ends where the paragraph ended; the left
  // half's mark is new, so it carries no revision (a second copy would reuse the id).
  if (para.pPr) {
    const s0 = left.indexOf("<w:pPr"), s1 = left.indexOf("</w:pPr>", s0);
    if (s0 >= 0 && s1 > s0) left = left.slice(0, s0) + dropMarkRevisions(left.slice(s0, s1)) + left.slice(s1);
  }
  const right = openP + pPr.full + opens.join("") + carry + src.slice(point, p.contentEnd) + "</w:p>";
  return [left, right];
}

/** A w:pPr's mark w:rPr without its revisions (w:ins, w:del, w:moveFrom, w:moveTo), and without the w:rPr when nothing is left. */
function dropMarkRevisions(pPr: string): string {
  return pPr.replace(/<w:rPr\b[^>]*>[\s\S]*?<\/w:rPr>/, (r) => r.replace(/<w:(ins|del|moveFrom|moveTo)\b[^>]*?(\/>|>[\s\S]*?<\/w:\1>)/g, "").replace(/^<w:rPr>\s*<\/w:rPr>$/, ""));
}

/** Last visible offset covered by an element (end of its last segment), -1 if none. */
function lastOffset(para: Para, el: XmlElementSpan): number {
  let end = -1;
  for (const s of para.segs) if (s.el.start >= el.start && s.el.end <= el.end) end = Math.max(end, s.off + s.len);
  return end;
}

/** Join paragraph b onto the end of a (Backspace at b's start, Delete at a's end). a's w:pPr wins. */
export function mergeParas(a: Para, b: Para): string {
  if (hasSectPr(a) || hasSectPr(b)) throw new EditRefused("cannot join paragraphs across a section break");
  const head = a.p.selfClosing ? a.src.slice(a.p.start, a.p.end).replace(/\s*\/>$/, ">") : a.src.slice(0, a.p.contentEnd);
  const tail = b.p.selfClosing ? "" : b.src.slice(b.pPr ? b.pPr.end : b.p.contentStart, b.p.contentEnd);
  return dropEmptyRuns(head + tail + "</w:p>");
}

/** Grapheme boundaries of the paragraph text, for caret steps. */
const seg = new Intl.Segmenter(undefined, { granularity: "grapheme" });
export function graphemeBounds(text: string): number[] {
  const out = [...seg.segment(text)].map((s) => s.index);
  out.push(text.length);
  return out;
}
export function nextBoundary(text: string, o: number, dir: 1 | -1): number {
  const b = graphemeBounds(text);
  if (dir > 0) return b.find((x) => x > o) ?? text.length;
  return [...b].reverse().find((x) => x < o) ?? 0;
}

// ---------- run formatting (bold, italic, underline) ----------

export type RunProp = "w:b" | "w:i" | "w:u";

/** Child order of w:rPr (ECMA-376 CT_RPr). Word refuses some files with children out of order. */
export const RPR_ORDER = ["w:rStyle", "w:rFonts", "w:b", "w:bCs", "w:i", "w:iCs", "w:caps", "w:smallCaps", "w:strike", "w:dstrike", "w:outline", "w:shadow", "w:emboss", "w:imprint", "w:noProof", "w:snapToGrid", "w:vanish", "w:webHidden", "w:color", "w:spacing", "w:w", "w:kern", "w:position", "w:sz", "w:szCs", "w:highlight", "w:u", "w:effect", "w:bdr", "w:shd", "w:fitText", "w:vertAlign", "w:rtl", "w:cs", "w:em", "w:lang", "w:eastAsianLayout", "w:specVanish", "w:oMath", "w:rPrChange"];
/** Child order of w:pPr (ECMA-376 CT_PPr). */
export const PPR_ORDER = ["w:pStyle", "w:keepNext", "w:keepLines", "w:pageBreakBefore", "w:framePr", "w:widowControl", "w:numPr", "w:suppressLineNumbers", "w:pBdr", "w:shd", "w:tabs", "w:suppressAutoHyphens", "w:kinsoku", "w:wordWrap", "w:overflowPunct", "w:topLinePunct", "w:autoSpaceDE", "w:autoSpaceDN", "w:bidi", "w:adjustRightInd", "w:snapToGrid", "w:spacing", "w:ind", "w:contextualSpacing", "w:mirrorIndents", "w:suppressOverlap", "w:jc", "w:textDirection", "w:textAlignment", "w:textboxTightWrap", "w:outlineLvl", "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr", "w:pPrChange"];

/**
 * Put `insert` (an element, or "" to only remove) into the container element
 * `src` (e.g. "<w:rPr>...</w:rPr>"), replacing any child named `name`, at its
 * schema place. Every other child stays byte for byte. Children not in the
 * order list (extensions) count as last.
 */
export function setChild(src: string, name: string, insert: string, order: string[]): string {
  const idx = indexXml(src);
  const root = idx.elements[0]!;
  let s = src;
  if (root.selfClosing) {
    if (!insert) return src;
    return src.replace(/\s*\/>$/, ">") + insert + `</${root.name}>`;
  }
  const kids = idx.children(root);
  const old = kids.find((k) => k.name === name);
  const rank = (n: string) => (order.includes(n) ? order.indexOf(n) : order.length);
  if (old) return s.slice(0, old.start) + insert + s.slice(old.end);
  if (!insert) return src;
  const after = kids.find((k) => rank(k.name) > rank(name));
  const at = after ? after.start : root.contentEnd;
  s = s.slice(0, at) + insert + s.slice(at);
  return s;
}

/** Is `prop` set on in this run's own w:rPr? true / false (explicitly off) / null (not set). */
export function explicitProp(para: Para, run: XmlElementSpan, prop: RunProp): boolean | null {
  const rPr = para.idx.children(run).find((k) => k.name === "w:rPr");
  const el = rPr && para.idx.children(rPr).find((k) => k.name === prop);
  if (!el) return null;
  const v = el.attributes["w:val"] ?? "";
  return prop === "w:u" ? v !== "none" : !/^(0|false|off)$/.test(v);
}

function propElement(prop: RunProp, on: boolean): string {
  if (prop === "w:u") return on ? '<w:u w:val="single"/>' : '<w:u w:val="none"/>';
  return on ? `<${prop}/>` : `<${prop} w:val="0"/>`;
}

/**
 * Set `prop` on visible text [a, b). Runs are split at the edges: the parts
 * outside keep the run exactly, the part inside gets the same w:rPr with only
 * `prop` changed. `inherited(o)` says whether the text at offset o shows the
 * property without the run setting it (from its style); then "off" writes
 * w:val="0" (w:u: "none") instead of removing nothing.
 */
/**
 * `freshId` gives a new revision id: when a run with a w:rPrChange is cut in pieces, each
 * piece after the first gets its own w:id, as ids must be unique (review 6, finding 15).
 */
export function formatRange(para: Para, a: number, b: number, prop: RunProp, on: boolean, inherited: (o: number) => boolean = () => false, freshId?: () => string, wrap?: Wrap): string {
  return restyleRange(para, a, b, (run, rPrSrc, first) => {
    const explicit = explicitProp(para, run, prop);
    const now = explicit ?? inherited(Math.max(a, first));
    if (now === on) return null;
    const want = on ? (explicit === null && inherited(Math.max(a, first)) ? "" : propElement(prop, true)) : explicit === true && !inherited(Math.max(a, first)) ? "" : propElement(prop, false);
    return setChild(rPrSrc || "<w:rPr/>", prop, want, RPR_ORDER);
  }, freshId, wrap);
}

/** Turns the old and the new w:rPr of a restyled piece into what is written (tracked changes add w:rPrChange). */
export type Wrap = (oldRPr: string, next: string) => string;

/**
 * Give the text [a, b) new run properties: `mid(run, rPr, firstOffset)` returns the
 * w:rPr for the part of the run inside the range (null: leave the run alone). Runs
 * are split at the edges; the parts outside keep the run exactly.
 */
export function restyleRange(para: Para, a: number, b: number, midOf: (run: XmlElementSpan, rPrSrc: string, first: number) => string | null, freshId?: () => string, wrap?: Wrap): string {
  if (a >= b) return para.src;
  const { src, idx } = para;
  const edits: Edit[] = [];
  const runs = [...new Set(para.segs.filter((s) => s.off < b && s.off + s.len > a && s.noType !== "ruby text").map((s) => s.run))];
  for (const run of runs) {
    const segs = para.segs.filter((s) => s.run === run);
    const first = segs[0]!.off;
    const rPr = idx.children(run).find((k) => k.name === "w:rPr");
    const rPrSrc = rPr ? src.slice(rPr.start, rPr.end) : "";
    let mid = midOf(run, rPrSrc, first);
    if (mid === null) continue;
    if (wrap) mid = wrap(rPrSrc, mid);
    if (/^<w:rPr\s*>\s*<\/w:rPr>$/.test(mid) || mid === "<w:rPr/>") mid = "";
    // Group the run's children before / inside / after [a, b).
    const groups: string[][] = [[], [], []];
    let pos = first;
    let started = false;
    for (const c of idx.children(run)) {
      if (c === rPr) continue;
      const seg = segs.find((s) => s.el === c);
      if (!seg) {
        groups[pos >= b ? 2 : started || pos > a ? 1 : 0]!.push(src.slice(c.start, c.end));
        continue;
      }
      if (seg.kind === "atom") {
        const g = seg.off >= b ? 2 : seg.off >= a ? 1 : 0;
        if (g === 1) started = true;
        groups[g]!.push(src.slice(c.start, c.end));
        pos = seg.off + 1;
        continue;
      }
      const cuts = [seg.off, Math.min(Math.max(a, seg.off), seg.off + seg.len), Math.min(Math.max(b, seg.off), seg.off + seg.len), seg.off + seg.len];
      for (let g = 0; g < 3; g++) {
        const x = cuts[g]!, y = cuts[g + 1]!;
        if (x >= y) continue;
        const piece = seg.text.slice(x - seg.off, y - seg.off);
        groups[g]!.push(tTag(src, c, piece) + src.slice(seg.raw[x - seg.off], seg.raw[y - seg.off]) + "</w:t>");
        if (g === 1) started = true;
      }
      pos = seg.off + seg.len;
    }
    const open = src.slice(run.start, run.contentStart);
    let pieces = 0;
    const renew = (x: string) => (pieces++ === 0 || !freshId ? x : x.replace(/(<w:rPrChange\b[^>]*?\sw:id=")[^"]*"/, (_m, h: string) => `${h}${freshId()}"`));
    const out = groups.map((g, k) => (g.length ? open + renew(k === 1 ? mid : rPrSrc) + g.join("") + "</w:r>" : "")).join("");
    edits.push({ start: run.start, end: run.end, insert: out });
  }
  return apply(src, edits);
}

// ---------- lists (w:numPr) ----------

export interface NumPr {
  numId: string | null;
  ilvl: number;
}

export function numPrOf(para: Para): NumPr | null {
  const np = para.pPr && para.idx.children(para.pPr).find((k) => k.name === "w:numPr");
  if (!np) return null;
  const kids = para.idx.children(np);
  return { numId: kids.find((k) => k.name === "w:numId")?.attributes["w:val"] ?? null, ilvl: Number(kids.find((k) => k.name === "w:ilvl")?.attributes["w:val"] ?? 0) };
}

/** Replace (or with "" remove) the paragraph's w:pPr child `name`; creates w:pPr when needed. */
export function setPPrChild(para: Para, name: string, insert: string): string {
  const { src, p, pPr } = para;
  if (pPr) {
    let next = setChild(src.slice(pPr.start, pPr.end), name, insert, PPR_ORDER);
    if (/^<w:pPr\s*>\s*<\/w:pPr>$/.test(next)) next = "";
    return src.slice(0, pPr.start) + next + src.slice(pPr.end);
  }
  if (!insert) return src;
  if (p.selfClosing) return src.replace(/\s*\/>$/, ">") + `<w:pPr>${insert}</w:pPr></w:p>`;
  return src.slice(0, p.contentStart) + `<w:pPr>${insert}</w:pPr>` + src.slice(p.contentStart);
}

export function numPrElement(numId: string, ilvl: number): string {
  return `<w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="${numId}"/></w:numPr>`;
}
