/**
 * Tracked changes (f3): with Track changes on, typing goes into w:ins, deleting moves
 * text into w:del (w:delText), formatting records the old properties in w:rPrChange /
 * w:pPrChange, Enter marks the new paragraph mark inserted and a join marks the mark
 * deleted. Accept / reject resolve one revision (by w:id) or all. Every function takes
 * one paragraph's source and returns its new source; ids come from the caller.
 *
 * Text inside someone else's revision stays read-only (para.ts locks w:ins text); text
 * inside a revision this session made is typed and deleted for real, as Word does.
 */
import { indexXml, type XmlElementSpan } from "@ooxml-editor/opc-patch";
import { deleteRange, EditRefused, markRPr, parsePara, PPR_ORDER, restyleRange, rPrOf, RPR_ORDER, setChild, textInsideT, type Para, type Seg } from "./para.js";
import { escapeXmlAttr } from "./xml-text.js";

export interface Reviser {
  /** A new revision id (unique in the part). */
  id(): string;
  author: string;
  /** ISO 8601, seconds. */
  date: string;
  /** Revision ids this session made: text inside them is ours to change. */
  own: Set<string>;
}

export const revAttrs = (r: Reviser, id: string) => ` w:id="${id}" w:author="${escapeXmlAttr(r.author)}" w:date="${r.date}"`;
const newId = (r: Reviser) => {
  const id = r.id();
  r.own.add(id);
  return id;
};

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

/** The innermost w:ins around a segment, and whether it is one of ours. */
function insOf(seg: Seg, r: Reviser): { el: XmlElementSpan; own: boolean } | null {
  const w = [...seg.wrappers].reverse().find((x) => x.name === "w:ins" || x.name === "w:moveTo");
  return w ? { el: w, own: w.name === "w:ins" && r.own.has(w.attributes["w:id"] ?? "") } : null;
}
/** A segment typing or deleting may touch: unlocked, or locked only by our own insertion. */
const free = (s: Seg, r: Reviser) => !s.noType || (s.noType === "tracked insertion" && insOf(s, r)?.own === true && !s.wrappers.some((w) => w.name === "w:fldSimple"));

/** Split the run holding offset o so that o is a run boundary (no-op when it already is). */
export function cutAt(para: Para, o: number, freshId?: () => string): Para {
  const s = para.segs.find((x) => x.kind === "text" && x.off < o && o < x.off + x.len);
  if (!s) return para;
  const end = Math.max(...para.segs.filter((x) => x.run === s.run).map((x) => x.off + x.len));
  return parsePara(restyleRange(para, o, end, (run, rPr) => (run === s.run ? rPr || "<w:rPr/>" : null), freshId));
}

/** Join neighbouring revisions of ours of the same kind (one w:ins or w:del right after another): typing a word makes one insertion. Empty ones of ours go. */
export function mergeOwn(src: string, r: Reviser): string {
  for (;;) {
    const idx = indexXml(src);
    const mine = (e: XmlElementSpan | undefined) => !!e && (e.name === "w:ins" || e.name === "w:del") && r.own.has(e.attributes["w:id"] ?? "") && idx.elements[e.parent]?.name !== "w:rPr";
    const empty = idx.elements.find((e) => mine(e) && (e.selfClosing || !src.slice(e.contentStart, e.contentEnd).trim()));
    if (empty) {
      src = src.slice(0, empty.start) + src.slice(empty.end);
      continue;
    }
    const pair = idx.elements.find((e) => {
      if (!mine(e)) return false;
      const sib = idx.children(idx.elements[e.parent]!);
      const next = sib[sib.indexOf(e) + 1];
      return !!next && mine(next) && next.name === e.name && next.start === e.end && next.attributes["w:author"] === e.attributes["w:author"];
    });
    if (!pair) return src;
    const sib = idx.children(idx.elements[pair.parent]!);
    const next = sib[sib.indexOf(pair) + 1]!;
    src = src.slice(0, pair.contentEnd) + src.slice(next.contentStart, next.contentEnd) + src.slice(pair.contentEnd, pair.end) + src.slice(next.end);
  }
}

/** Insert text at o as a tracked insertion. */
export function insertTracked(para: Para, o: number, text: string, r: Reviser): string {
  text = text.replace(/[\r\n]/g, "");
  if (!text) return para.src;
  // Inside (or at the end of) one of our insertions: type into it.
  const mine = para.segs.find((s) => s.kind === "text" && s.off < o && o <= s.off + s.len && insOf(s, r)?.own) ?? para.segs.find((s) => s.kind === "text" && s.off === o && o > 0 && insOf(s, r)?.own);
  if (mine) {
    const at = mine.raw[o - mine.off]!;
    const src = para.src;
    const tag = /\s/.test(text) || /\s/.test(mine.text) ? src.slice(mine.el.start, mine.el.contentStart).replace(/^<w:t(?![^>]*xml:space)/, '<w:t xml:space="preserve"') : src.slice(mine.el.start, mine.el.contentStart);
    return mergeOwn(src.slice(0, mine.el.start) + tag + src.slice(mine.el.contentStart, at) + textInsideT(text) + src.slice(at), r);
  }
  // Inside someone else's insertion (or any locked text): refused, as without tracking.
  const lockedAt = para.segs.find((s) => s.off < o && o < s.off + s.len && !free(s, r));
  if (lockedAt) throw new EditRefused(`cannot type inside a ${lockedAt.noType}`);
  const p = cutAt(para, o, r.id);
  const t = (rPr: string) => `<w:ins${revAttrs(r, newId(r))}><w:r>${rPr}<w:t xml:space="preserve">${textInsideT(text)}</w:t></w:r></w:ins>`;
  // After the run that ends here, or before the one that starts here; out of anyone's w:ins.
  const outOfIns = (s: Seg, end: boolean) => {
    const w = s.wrappers.find((x) => x.name === "w:ins" || x.name === "w:moveTo");
    return end ? (w ? w.end : s.run.end) : w ? w.start : s.run.start;
  };
  const left = [...p.segs].reverse().find((s) => s.off + s.len === o && s.fieldDepthAfter === 0 && (free(s, r) || s.noType === "tracked insertion"));
  const right = p.segs.find((s) => s.off === o && (free(s, r) || s.noType === "tracked insertion"));
  const lIns = left && insOf(left, r), rIns = right && insOf(right, r);
  if (lIns && rIns && lIns.el.start === rIns.el.start && !lIns.own) throw new EditRefused("cannot type inside a tracked insertion");
  if (left) return mergeOwn(apply(p.src, [{ start: outOfIns(left, true), end: outOfIns(left, true), insert: t(rPrOf(p, left.run)) }]), r);
  if (right) return mergeOwn(apply(p.src, [{ start: outOfIns(right, false), end: outOfIns(right, false), insert: t(rPrOf(p, right.run)) }]), r);
  if (p.segs.some((s) => s.off <= o && o <= s.off + s.len)) throw new EditRefused(`cannot type inside a ${p.segs.find((s) => s.noType)?.noType ?? "locked run"}`);
  // Empty paragraph (or only deleted text): after the w:pPr, with the mark's properties.
  const at = p.p.selfClosing ? -1 : p.pPr ? p.pPr.end : p.p.contentStart;
  if (at < 0) return p.src.replace(/\s*\/>$/, ">") + t(markRPr(p)) + "</w:p>";
  // Behind any deleted runs at the start, so the new text reads after what was deleted.
  let pos = at;
  for (const c of p.idx.children(p.p)) if (c.start >= at && c.name === "w:del") pos = c.end;
  return mergeOwn(apply(p.src, [{ start: pos, end: pos, insert: t(markRPr(p)) }]), r);
}

/** Delete the visible text [a, b) as a tracked deletion; text of our own insertions goes for real. */
export function deleteTracked(para: Para, a: number, b: number, r: Reviser): string {
  if (a >= b) return para.src;
  for (const s of para.segs) if (s.off < b && s.off + s.len > a && !free(s, r)) throw new EditRefused(`cannot delete inside a ${s.noType}`);
  let p = cutAt(cutAt(para, b, r.id), a, r.id);
  // Our own inserted text: really deleted.
  const ownRanges = p.segs.filter((s) => s.off >= a && s.off + s.len <= b && insOf(s, r)?.own).map((s) => [s.off, s.off + s.len] as const);
  for (const [x, y] of [...ownRanges].reverse()) p = parsePara(deleteRange(p, x, y, (s) => free(s, r)));
  const shift = (o: number) => o - ownRanges.filter(([, y]) => y <= o).reduce((n, [x, y]) => n + y - x, 0);
  const lo = shift(a), hi = shift(b);
  p = parsePara(dropEmptyOwn(p.src, r));
  const runs = [...new Set(p.segs.filter((s) => s.off >= lo && s.off + s.len <= hi).map((s) => s.run))];
  const edits: Edit[] = [];
  for (const run of runs) {
    const body = p.src.slice(run.start, run.end).replace(/<w:t(\s[^>]*)?>/g, (_m, at?: string) => `<w:delText${at ?? ""}>`).replace(/<\/w:t>/g, "</w:delText>").replace(/<w:t(\s[^>]*)?\/>/g, "");
    edits.push({ start: run.start, end: run.end, insert: `<w:del${revAttrs(r, newId(r))}>${body}</w:del>` });
  }
  return mergeOwn(apply(p.src, edits), r);
}

/** Runs of ours left with no text, and our insertions left empty. */
function dropEmptyOwn(src: string, r: Reviser): string {
  return src.replace(/<w:ins w:id="(\d+)"([^>]*)>((?:(?!<\/w:ins>)[\s\S])*)<\/w:ins>/g, (m, id: string, at: string, inner: string) => {
    if (!r.own.has(id)) return m;
    const kept = inner.replace(/<w:r>(?:<w:rPr\/>|<w:rPr>(?:(?!<\/w:rPr>)[\s\S])*<\/w:rPr>)?(?:<w:t(?:\s[^>]*)?><\/w:t>)*<\/w:r>/g, "");
    return kept ? `<w:ins w:id="${id}"${at}>${kept}</w:ins>` : "";
  });
}

/** Wrap a run-property change: the new w:rPr records the old one in w:rPrChange (kept when it already has one). */
export function trackRPr(oldRPr: string, next: string, r: Reviser): string {
  if (/<w:rPrChange\b/.test(next)) return next;
  const inner = oldRPr ? oldRPr.replace(/^<w:rPr\b[^>]*>/, "<w:rPr>").replace(/^<w:rPr\/>$/, "<w:rPr/>") : "<w:rPr/>";
  return setChild(next || "<w:rPr/>", "w:rPrChange", `<w:rPrChange${revAttrs(r, newId(r))}>${inner}</w:rPrChange>`, RPR_ORDER);
}

/** The paragraph with its w:pPr change recorded in w:pPrChange (the old direct properties, without mark, section and change). */
export function trackPPr(before: Para, afterSrc: string, r: Reviser): string {
  const after = parsePara(afterSrc);
  if (!after.pPr || (after.pPr && after.idx.children(after.pPr).some((k) => k.name === "w:pPrChange"))) return afterSrc;
  let old = "";
  if (before.pPr) for (const k of before.idx.children(before.pPr)) if (!/^w:(rPr|sectPr|pPrChange)$/.test(k.name)) old += before.src.slice(k.start, k.end);
  const pPrSrc = after.src.slice(after.pPr.start, after.pPr.end);
  const next = setChild(pPrSrc, "w:pPrChange", `<w:pPrChange${revAttrs(r, newId(r))}>${old ? `<w:pPr>${old}</w:pPr>` : "<w:pPr/>"}</w:pPrChange>`, PPR_ORDER);
  return after.src.slice(0, after.pPr.start) + next + after.src.slice(after.pPr.end);
}

/** Mark the paragraph's mark as inserted (Enter) or deleted (a join) by us. */
export function markMark(para: Para, kind: "ins" | "del", r: Reviser): string {
  const el = `<w:${kind}${revAttrs(r, newId(r))}/>`;
  const { src, p, pPr } = para;
  if (!pPr) {
    const add = `<w:pPr><w:rPr>${el}</w:rPr></w:pPr>`;
    return p.selfClosing ? src.replace(/\s*\/>$/, ">") + add + "</w:p>" : src.slice(0, p.contentStart) + add + src.slice(p.contentStart);
  }
  const pSrc = src.slice(pPr.start, pPr.end);
  const rPr = para.idx.children(pPr).find((k) => k.name === "w:rPr");
  const nextR = rPr ? setChild(src.slice(rPr.start, rPr.end), `w:${kind}`, el, ["w:ins", "w:del", "w:moveFrom", "w:moveTo", ...RPR_ORDER]) : `<w:rPr>${el}</w:rPr>`;
  const next = rPr ? pSrc.slice(0, rPr.start - pPr.start) + nextR + pSrc.slice(rPr.end - pPr.start) : setChild(pSrc, "w:rPr", nextR, PPR_ORDER);
  return src.slice(0, pPr.start) + next + src.slice(pPr.end);
}

// ---------- the revisions of a story, accept and reject ----------

export type RevKind = "insert" | "delete" | "format" | "paragraph format" | "inserted paragraph mark" | "deleted paragraph mark";
export interface RevInfo {
  id: string;
  kind: RevKind;
  author: string;
  date: string;
  /** Paragraph indexes (of the story) holding it. */
  paras: number[];
  /** A few characters of its text. */
  text: string;
}

const isMarkRev = (idx: ReturnType<typeof indexXml>, e: XmlElementSpan) => {
  const rp = idx.elements[e.parent];
  return rp?.name === "w:rPr" && idx.elements[rp.parent]?.name === "w:pPr";
};

/** Every revision in the given paragraph sources, by id, in document order. */
export function listRevisions(srcs: readonly string[]): RevInfo[] {
  const by = new Map<string, RevInfo>();
  srcs.forEach((src, i) => {
    const idx = indexXml(src);
    for (const e of idx.elements) {
      if (!/^w:(ins|del|rPrChange|pPrChange)$/.test(e.name)) continue;
      const id = e.attributes["w:id"];
      if (id === undefined) continue;
      const mark = isMarkRev(idx, e);
      const kind: RevKind = e.name === "w:rPrChange" ? "format" : e.name === "w:pPrChange" ? "paragraph format" : mark ? (e.name === "w:ins" ? "inserted paragraph mark" : "deleted paragraph mark") : e.name === "w:ins" ? "insert" : "delete";
      // A w:ins/w:del inside a run's w:rPr marks the run itself (Word writes it on the paragraph mark only); left out.
      if (!mark && (e.name === "w:ins" || e.name === "w:del") && idx.elements[e.parent]?.name === "w:rPr") continue;
      const text = e.name === "w:ins" || e.name === "w:del" ? idx.elements.filter((t) => (t.name === "w:t" || t.name === "w:delText") && t.start > e.start && t.end < e.end).map((t) => src.slice(t.contentStart, t.contentEnd)).join("") : "";
      const info = by.get(id) ?? { id, kind, author: e.attributes["w:author"] ?? "", date: e.attributes["w:date"] ?? "", paras: [], text: "" };
      if (!info.paras.includes(i)) info.paras.push(i);
      info.text = (info.text + text).slice(0, 40);
      by.set(id, info);
    }
  });
  return [...by.values()];
}

/**
 * Accept (true) or reject (false) revision `id` in one paragraph. Returns the new
 * source, and `join` when the paragraph mark goes (an accepted deleted mark, a
 * rejected inserted one): the caller joins the paragraph with the next.
 */
export function resolveIn(src: string, id: string, accept: boolean): { src: string; join: boolean } {
  const idx = indexXml(src);
  const edits: Edit[] = [];
  let join = false;
  for (const e of idx.elements) {
    if (!/^w:(ins|del|rPrChange|pPrChange)$/.test(e.name) || e.attributes["w:id"] !== id) continue;
    const whole = { start: e.start, end: e.end, insert: "" };
    if (isMarkRev(idx, e)) {
      edits.push(whole);
      if ((e.name === "w:del") === accept) join = true;
      continue;
    }
    if (e.name === "w:ins" || e.name === "w:del") {
      if (idx.elements[e.parent]?.name === "w:rPr") continue;
      const keep = (e.name === "w:ins") === accept;
      if (!keep) edits.push(whole);
      else {
        let inner = e.selfClosing ? "" : src.slice(e.contentStart, e.contentEnd);
        if (e.name === "w:del") inner = inner.replace(/<w:delText(\s[^>]*)?>/g, (_m, a?: string) => `<w:t${a ?? ""}>`).replace(/<\/w:delText>/g, "</w:t>").replace(/<w:delInstrText(\s[^>]*)?>/g, (_m, a?: string) => `<w:instrText${a ?? ""}>`).replace(/<\/w:delInstrText>/g, "</w:instrText>");
        edits.push({ start: e.start, end: e.end, insert: inner });
      }
      continue;
    }
    // A property change: accepting drops the record; rejecting puts the old properties back.
    const parent = idx.elements[e.parent]!;
    if (accept) {
      edits.push(whole);
      continue;
    }
    const old = idx.children(e)[0];
    const oldSrc = old ? src.slice(old.start, old.end) : "";
    if (e.name === "w:rPrChange") {
      const inner = /^<w:rPr\s*\/>$/.test(oldSrc) ? "" : oldSrc.replace(/^<w:rPr\b[^>]*>/, "").replace(/<\/w:rPr>$/, "");
      edits.push({ start: parent.start, end: parent.end, insert: inner ? `<w:rPr>${inner}</w:rPr>` : "" });
    } else {
      // w:pPr: the old direct properties, then the mark's w:rPr and the section as they are.
      const inner = /^<w:pPr\s*\/>$/.test(oldSrc) ? "" : oldSrc.replace(/^<w:pPr\b[^>]*>/, "").replace(/<\/w:pPr>$/, "");
      const kept = idx.children(parent).filter((k) => k.name === "w:rPr" || k.name === "w:sectPr").map((k) => src.slice(k.start, k.end)).join("");
      edits.push({ start: parent.start, end: parent.end, insert: inner || kept ? `<w:pPr>${inner}${kept}</w:pPr>` : "" });
    }
  }
  let out = apply(src, edits);
  // A mark w:rPr left empty goes, and so does an empty w:pPr.
  out = out.replace(/<w:rPr><\/w:rPr>(?=<\/w:pPr>)/, "").replace(/<w:pPr><\/w:pPr>/, "");
  return { src: out, join };
}

export { indexXml };
