/**
 * The text of one shape as an editable model, read from and written back to
 * the slide XML source without touching anything outside the shape's
 * <p:txBody>.
 *
 * Rules (REVIEW.md finding 3, docs/handover/a2.md):
 * - A run keeps its <a:rPr> source verbatim; typed text goes into the run it
 *   lands in. At a boundary between two runs it joins the LEFT run (the one
 *   the caret is after), at a paragraph start the first run.
 * - <a:fld>, <a:br> and any other paragraph child we do not edit are atoms:
 *   one caret position each, kept byte for byte.
 * - Enter splits the paragraph; the new <a:p> copies the pPr and endParaRPr
 *   source verbatim.
 * - A paragraph with no run (an empty placeholder) gets a new <a:r> whose
 *   rPr comes from the endParaRPr, else from a neighbouring atom's rPr.
 * - Paragraphs nobody changed are written back as their original source.
 * - Every operation records the original paragraphs it changed or removed
 *   (`Body.touched`, by the paragraph's key in the original file), so the
 *   declaration comes from the operations, not from a diff (review 2, P2).
 */
import type { XmlElementSpan, XmlIndex } from "@ooxml-editor/opc-patch";
import { decodeXmlChars, escapeXmlText } from "./xml-text.js";

export interface RunItem {
  kind: "r";
  rPr: string; // source of <a:rPr .../> or ""
  text: string; // decoded
  rest: string; // source of other children of <a:r>, kept after <a:t>
}
export interface AtomItem {
  kind: "atom";
  tag: string; // "a:fld", "a:br", other
  src: string; // exact source
  text: string; // what the overlay shows (field text, "\n" for a:br)
  rPr: string; // its <a:rPr> source, for a run created next to it
}
export type Item = RunItem | AtomItem;

export interface Para {
  open: string; // "<a:p>" or the original start tag
  pPr: string;
  items: Item[];
  endPara: string; // source of <a:endParaRPr .../> or ""
  orig: number | null; // index of the source paragraph, null when new
  /** Its paragraph key in the ORIGINAL file (index among the txBody's a:p), null when an edit created it. */
  key: number | null;
  dirty: boolean;
  src: string | null;
}

export interface Body {
  paras: Para[];
  /** Spans of the original paragraphs in the base text. */
  origSpans: { start: number; end: number }[];
  /** Where to put a new text body when the shape (or table cell) has none. */
  insertTxBodyAt: number | null;
  /** The text body's element: p:txBody in a shape, a:txBody in a table cell. */
  txTag: "p:txBody" | "a:txBody";
  /** bodyPr source, for the overlay (insets, anchor, autofit). */
  bodyPr: string;
  /** Original paragraph keys the edits changed, split, merged or removed (the op log the declaration is built from). */
  touched: Set<number>;
}

export interface Pos {
  p: number;
  o: number;
}

const slice = (t: string, e: XmlElementSpan) => t.slice(e.start, e.end);

/** Find the <p:sp> that owns p:cNvPr[@id = shapeId] in a slide part. */
export function findShape(idx: XmlIndex, shapeId: string): XmlElementSpan | null {
  const hits: XmlElementSpan[] = [];
  for (const el of idx.elements) {
    if (el.name !== "p:cNvPr" || el.attributes.id !== shapeId) continue;
    const nv = idx.elements[el.parent];
    const sp = nv ? idx.elements[nv.parent] : undefined;
    if (nv?.name === "p:nvSpPr" && sp?.name === "p:sp") hits.push(sp);
  }
  return hits.length === 1 ? hits[0]! : null;
}

/** The text of a p:sp, or of an a:tc (a table cell, whose body is an a:txBody and comes first). */
export function parseBody(idx: XmlIndex, sp: XmlElementSpan): Body {
  const t = idx.text;
  const kids = idx.children(sp);
  const txTag = sp.name === "a:tc" ? "a:txBody" : "p:txBody";
  const tx = kids.find((k) => k.name === txTag);
  if (!tx) {
    // shortcut: a self-closing <a:tc/> has no place for a body; the editor refuses such a cell.
    const at = txTag === "a:txBody" ? (kids[0]?.start ?? sp.contentEnd) : (kids.find((k) => k.name === "p:extLst")?.start ?? sp.contentEnd);
    return {
      paras: [{ open: "<a:p>", pPr: "", items: [], endPara: "", orig: null, key: null, dirty: true, src: null }],
      origSpans: [],
      insertTxBodyAt: at,
      txTag,
      bodyPr: "",
      touched: new Set(),
    };
  }
  const txKids = idx.children(tx);
  const bodyPrEl = txKids.find((k) => k.name === "a:bodyPr");
  const paras: Para[] = [];
  const origSpans: { start: number; end: number }[] = [];
  for (const p of txKids.filter((k) => k.name === "a:p")) {
    const items: Item[] = [];
    let pPr = "", endPara = "";
    for (const c of idx.children(p)) {
      if (c.name === "a:pPr") pPr = slice(t, c);
      else if (c.name === "a:endParaRPr") endPara = slice(t, c);
      else if (c.name === "a:r") {
        let rPr = "", text = "", rest = "";
        for (const rc of idx.children(c)) {
          if (rc.name === "a:rPr") rPr = slice(t, rc);
          else if (rc.name === "a:t") text = decodeXmlChars(t.slice(rc.contentStart, rc.contentEnd));
          else rest += slice(t, rc);
        }
        items.push({ kind: "r", rPr, text, rest });
      } else {
        const rPrEl = idx.children(c).find((k) => k.name === "a:rPr");
        const tEl = idx.children(c).find((k) => k.name === "a:t");
        items.push({
          kind: "atom",
          tag: c.name,
          src: slice(t, c),
          text: c.name === "a:br" ? "\n" : tEl ? decodeXmlChars(t.slice(tEl.contentStart, tEl.contentEnd)) : "",
          rPr: rPrEl ? slice(t, rPrEl) : "",
        });
      }
    }
    const open = p.selfClosing ? "<a:p>" : t.slice(p.start, p.contentStart);
    paras.push({ open, pPr, items, endPara, orig: origSpans.length, key: origSpans.length, dirty: false, src: slice(t, p) });
    origSpans.push({ start: p.start, end: p.end });
  }
  return { paras, origSpans, insertTxBodyAt: null, txTag, bodyPr: bodyPrEl ? slice(t, bodyPrEl) : "", touched: new Set() };
}

// ---------- text view ----------

export const itemLength = (it: Item) => (it.kind === "r" ? it.text.length : 1);
export const paraLength = (p: Para) => p.items.reduce((n, it) => n + itemLength(it), 0);
export const plainText = (b: Body) => b.paras.map((p) => p.items.map((it) => (it.kind === "r" ? it.text : it.tag === "a:br" ? "\n" : it.text)).join("")).join("\n");

export function comparePos(a: Pos, b: Pos): number {
  return a.p - b.p || a.o - b.o;
}

// ---------- operations ----------

/** Mark a paragraph changed, and record its original key in the op log. */
function touch(body: Body, p: Para): void {
  p.dirty = true;
  if (p.key !== null) body.touched.add(p.key);
}

function toRPr(endPara: string): string {
  if (!endPara) return "";
  return endPara.replace(/^<a:endParaRPr\b/, "<a:rPr").replace(/<\/a:endParaRPr>$/, "</a:rPr>");
}
function toEndPara(rPr: string): string {
  if (!rPr) return "";
  return rPr.replace(/^<a:rPr\b/, "<a:endParaRPr").replace(/<\/a:rPr>$/, "</a:endParaRPr>");
}

/** Split items at offset o so that a boundary exists there; returns the item index after it. */
function splitAt(p: Para, o: number): number {
  let at = 0;
  for (let i = 0; i < p.items.length; i++) {
    const it = p.items[i]!;
    const len = itemLength(it);
    if (o === at) return i;
    if (o < at + len && it.kind === "r") {
      const cut = o - at;
      p.items.splice(i, 1, { ...it, text: it.text.slice(0, cut) }, { ...it, text: it.text.slice(cut) });
      return i + 1;
    }
    at += len;
  }
  return p.items.length;
}

/** Delete [a, b). Paragraphs between are removed; the first keeps its pPr. */
export function deleteRange(body: Body, a: Pos, b: Pos): Pos {
  if (comparePos(a, b) > 0) [a, b] = [b, a];
  if (comparePos(a, b) === 0) return a;
  const pa = body.paras[a.p]!, pb = body.paras[b.p]!;
  // The first run the range touches: if the delete leaves the paragraph with no
  // run, an empty run keeps its format, so text typed next keeps it (review 4, finding 8).
  const fmt = firstRunFrom(body, a, b);
  if (a.p === b.p) {
    const i = splitAt(pa, a.o);
    const j = splitAt(pa, b.o); // splitting at or after item i leaves i valid
    pa.items.splice(i, j - i);
    // The two ends of one run cut by the delete are one run again (review 7, finding 9: a
    // Delete inside a hyperlink run left two runs with the same link).
    const l = pa.items[i - 1], r = pa.items[i];
    if (i > 0 && l?.kind === "r" && r?.kind === "r" && l.rPr === r.rPr && l.rest === r.rest && l.text && r.text) pa.items.splice(i - 1, 2, { ...l, text: l.text + r.text });
    keepRunFormat(pa);
  } else {
    const i = splitAt(pa, a.o);
    pa.items.length = i;
    const j = splitAt(pb, b.o);
    pa.items.push(...pb.items.slice(j));
    if (!paraHasRun(pa) && pb.endPara && !pa.endPara) pa.endPara = pb.endPara;
    // The paragraphs after the first are merged into it or removed.
    for (const gone of body.paras.splice(a.p + 1, b.p - a.p)) if (gone.key !== null) body.touched.add(gone.key);
  }
  if (fmt && !paraHasRun(pa)) pa.items.splice(splitAt(pa, a.o), 0, { ...fmt, text: "" });
  touch(body, pa);
  return a;
}

/** The first run at or after pos (in its paragraph, else the next ones), no further than `end` (review 6 sweep: not a run after the deleted range). */
function firstRunFrom(body: Body, pos: Pos, end: Pos): RunItem | null {
  for (let p = pos.p; p <= end.p && p < body.paras.length; p++) {
    let at = 0;
    for (const it of body.paras[p]!.items) {
      if (p === end.p && at >= end.o && !(p === pos.p && end.o === pos.o)) return null;
      if (it.kind === "r" && (p > pos.p || at + itemLength(it) > pos.o)) return it;
      at += itemLength(it);
    }
  }
  return null;
}

const paraHasRun = (p: Para) => p.items.some((it) => it.kind === "r");

/** After a delete leaves no run in the paragraph, remember the format in endParaRPr. */
function keepRunFormat(p: Para): void {
  if (!p.endPara && !p.items.some((it) => it.kind === "r" && it.text.length > 0)) {
    const r = p.items.find((it): it is RunItem => it.kind === "r" && it.rPr !== "");
    if (r) p.endPara = toEndPara(r.rPr);
  }
}

/** Insert text with no newline at pos. Returns the position after it. */
function insertInline(body: Body, pos: Pos, text: string): Pos {
  const p = body.paras[pos.p]!;
  if (!text) return pos;
  touch(body, p);
  let at = 0;
  let left: { i: number; it: Item } | null = null;
  let right: { i: number; it: Item } | null = null;
  for (let i = 0; i < p.items.length; i++) {
    const it = p.items[i]!;
    const len = itemLength(it);
    if (it.kind === "r" && pos.o > at && pos.o < at + len) {
      it.text = it.text.slice(0, pos.o - at) + text + it.text.slice(pos.o - at);
      return { p: pos.p, o: pos.o + text.length };
    }
    if (at + len === pos.o && !right) left = { i, it };
    if (at === pos.o && !right) right = { i, it };
    at += len;
  }
  if (left?.it.kind === "r") {
    left.it.text += text;
    return { p: pos.p, o: pos.o + text.length };
  }
  // Right after a line break the text goes on in the break's format (the format before it, insertLineBreak), not the
  // next run's (the r17 input-path property test).
  const br = left?.it.kind === "atom" && (left.it as AtomItem).tag === "a:br" ? (left.it as AtomItem) : null;
  if (br?.rPr && !(right?.it.kind === "r" && right.it.rPr === br.rPr)) {
    p.items.splice(left!.i + 1, 0, { kind: "r", rPr: br.rPr, text, rest: "" });
    return { p: pos.p, o: pos.o + text.length };
  }
  if (right?.it.kind === "r") {
    right.it.text = text + right.it.text;
    return { p: pos.p, o: pos.o + text.length };
  }
  // No run on either side: a new run. Format from the endParaRPr, else an atom beside it.
  const nearAtom = (left?.it.kind === "atom" ? left.it : right?.it.kind === "atom" ? right.it : null) as AtomItem | null;
  const rPr = toRPr(p.endPara) || nearAtom?.rPr || "";
  const index = left ? left.i + 1 : right ? right.i : p.items.length;
  p.items.splice(index, 0, { kind: "r", rPr, text, rest: "" });
  return { p: pos.p, o: pos.o + text.length };
}

/** An rPr without its hyperlinks (a:hlinkClick, a:hlinkMouseOver). */
export const unlinked = (rPr: string) => rPr.replace(/<a:hlink(Click|MouseOver)\b[^>]*\/>|<a:hlink(Click|MouseOver)\b[^>]*>[\s\S]*?<\/a:hlink(Click|MouseOver)>/g, "");

/** Enter: split the paragraph at pos. The new paragraph copies pPr and endParaRPr. */
export function splitParagraph(body: Body, pos: Pos): Pos {
  const p = body.paras[pos.p]!;
  const i = splitAt(p, pos.o);
  const tail = p.items.splice(i);
  // An empty side keeps the run format so typing there keeps it: the run next to the split (the last one before
  // it, the first one after it), as PowerPoint does. Review 15: the first run of the paragraph was taken, so text
  // typed after Enter at the end of a line got the line's first format (found by the expected-result oracle).
  const isRun = (it: Item): it is RunItem => it.kind === "r";
  const tailRun = tail.find(isRun), headRun = [...p.items].reverse().find(isRun);
  // ... but not its hyperlink: text typed in the new paragraph is not part of the link (review 6 sweep).
  if (!tail.length && headRun) tail.push({ ...headRun, rPr: unlinked(headRun.rPr), text: "" });
  if (!p.items.length && tailRun) p.items.push({ ...tailRun, rPr: unlinked(tailRun.rPr), text: "" });
  // Nor does its end mark: a linked a:endParaRPr copied would be a new link (POI PPTWithAttachments.pptm, p-pptx).
  const np: Para = { open: p.open, pPr: p.pPr, items: tail, endPara: unlinked(p.endPara), orig: null, key: null, dirty: true, src: null };
  touch(body, p);
  body.paras.splice(pos.p + 1, 0, np);
  return { p: pos.p + 1, o: 0 };
}

/** Shift+Enter: an <a:br> carrying the format of the run before it. */
export function insertLineBreak(body: Body, pos: Pos): Pos {
  const p = body.paras[pos.p]!;
  const i = splitAt(p, pos.o);
  let rPr = "";
  for (let k = i - 1; k >= 0 && !rPr; k--) rPr = p.items[k]!.rPr;
  for (let k = i; k < p.items.length && !rPr; k++) rPr = p.items[k]!.rPr;
  if (!rPr) rPr = toRPr(p.endPara);
  const src = rPr ? `<a:br>${rPr}</a:br>` : "<a:br/>";
  p.items.splice(i, 0, { kind: "atom", tag: "a:br", src, text: "\n", rPr });
  touch(body, p);
  return { p: pos.p, o: pos.o + 1 };
}

/** Replace [a, b) with text; "\n" in text makes new paragraphs. */
export function replaceText(body: Body, a: Pos, b: Pos, text: string): Pos {
  let pos = deleteRange(body, a, b);
  const lines = text.replace(/\r\n?/g, "\n").split("\n");
  lines.forEach((line, k) => {
    if (k > 0) pos = splitParagraph(body, pos);
    pos = insertInline(body, pos, line);
  });
  return pos;
}

// ---------- serialization ----------

function serializePara(p: Para): string {
  if (!p.dirty && p.src !== null) return p.src;
  const items = p.items.filter((it) => it.kind === "atom" || it.text.length > 0);
  let endPara = p.endPara;
  if (!items.some((it) => it.kind === "r") && !endPara) {
    const r = p.items.find((it): it is RunItem => it.kind === "r" && it.rPr !== "");
    if (r) endPara = toEndPara(r.rPr);
  }
  const body = items
    .map((it) => (it.kind === "atom" ? it.src : `<a:r>${it.rPr}<a:t>${escapeXmlText(it.text)}</a:t>${it.rest}</a:r>`))
    .join("");
  return `${p.open}${p.pPr}${body}${endPara}</a:p>`;
}

/** The part text with this body written back, changing only what changed. */
export function applyBody(base: string, body: Body): string {
  const n = body.origSpans.length, m = body.paras.length;
  if (body.insertTxBodyAt !== null) {
    return base.slice(0, body.insertTxBodyAt) + `<${body.txTag}><a:bodyPr/><a:lstStyle/>${body.paras.map(serializePara).join("")}</${body.txTag}>` + base.slice(body.insertTxBodyAt);
  }
  const same = (mi: number, oi: number) => {
    const p = body.paras[mi]!;
    return p.orig === oi && !p.dirty;
  };
  let k = 0;
  while (k < n && k < m && same(k, k)) k++;
  let s = 0;
  while (s < n - k && s < m - k && same(m - 1 - s, n - 1 - s)) s++;
  const mid = body.paras.slice(k, m - s).map(serializePara).join("");
  if (k <= n - 1 - s) return base.slice(0, body.origSpans[k]!.start) + mid + base.slice(body.origSpans[n - 1 - s]!.end);
  if (!mid) return base;
  const at = k > 0 ? body.origSpans[k - 1]!.end : body.origSpans[0]!.start;
  return base.slice(0, at) + mid + base.slice(at);
}

/** The part text with this shape's paragraphs replaced by one empty <a:p/>, for the "hidden text" render. */
export function emptiedText(base: string, body: Body): string {
  if (!body.origSpans.length) return base;
  return base.slice(0, body.origSpans[0]!.start) + "<a:p/>" + base.slice(body.origSpans[body.origSpans.length - 1]!.end);
}
