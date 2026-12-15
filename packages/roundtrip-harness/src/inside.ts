/**
 * L11 inside-declared: what changed INSIDE a declared element.
 *
 * L6/L7 only look outside the declared element, so a wide declaration (a root,
 * p:spTree, sheetData) would let anything inside change. L11 splits the
 * declared element into keyed children and compares them one by one:
 *
 * - keyed items: shapes by p:cNvPr@id, rows and cells by @r, shared strings by
 *   position, content-type entries by PartName / Extension, relationships by
 *   Id, defined names, sheets, merge cells, number formats, an a:xfrm, a
 *   p:txBody. Each item is compared as its "shell": its text with nested items
 *   cut out. An item may differ, appear or vanish only when its key is in the
 *   declaration's `changed` list; the shell of the declared element itself
 *   (what is left when every item is cut out) must not differ at all.
 * - append-only (`append: true`, written `part#element+`): the original content
 *   of the element must be kept byte for byte as a prefix; the start tag may
 *   change (counts) and content may only be added at the end.
 * - text bodies (p:txBody declared, or an allowed `txBody` key): paragraphs may
 *   change (that is the text edit), but every property element in them
 *   (a:pPr, a:rPr, a:endParaRPr, read with endParaRPr = rPr) and every atom
 *   (a:fld, a:br, others) must be a byte copy of one in the original text body.
 *
 * - DOCX paragraphs (`w:p` with no `w:p` inside, e.g. not a text-box host):
 *   key `p:<n>`, n = position among those paragraphs in the ORIGINAL part, in
 *   document order; `p:+<k>` allows k new paragraphs. Every original paragraph
 *   whose key is not declared must appear byte-identical and in order in the
 *   saved element; saved paragraphs that match no original one may number at
 *   most the declared changed + new ones; everything outside the paragraphs
 *   (tables, rows, cells, section properties) must be identical. A declared
 *   single `w:p` is the change itself.
 * - DOCX text-box anchors (a `w:p` that holds other paragraphs): key
 *   `host:<n>`, n = position among those paragraphs in the ORIGINAL part, in
 *   document order. A declared host's own content (runs, properties) may
 *   change; its drawing objects (w:drawing, w:pict, w:object,
 *   mc:AlternateContent, text-box paragraphs cut out) must stay byte-identical
 *   and in order, and its text-box paragraphs stay under the paragraph rules.
 */
import type { XmlElementSpan, XmlIndex } from "@ooxml-editor/opc-patch";
import { canonicalName, isShallow, keyOf, SHALLOW } from "@ooxml-editor/keys";
import { align } from "./align.js";
import { alignParagraphs, type ParagraphAlignment } from "./paragraphs.js";
import { checkSheet } from "./sheet-rules.js";
import { checkAnchors } from "./xlsx-anchors.js";
import { checkChartRefs } from "./xlsx-chart-refs.js";
import { checkTables, checkXmlCells } from "./xlsx-tables.js";
import { markerProblems, pptxMarkerProblems } from "./word-markers.js";
import { insignificant } from "./ws.js";
import { formatFree } from "./pptx-format.js";
import { charScopeProblems, rejectProblems, unescapeXml } from "./docx-scope.js";
import { planTables, readTableKeys } from "./docx-tables.js";
import { declaredMarker, declaredRefRun, dropDeclaredRevs, holdsDeclaredLink, markRevDeclared, readFormatKey, readIdKeys, rejectedProps, stripPPr, stripRPr, type Freed, type FormatKeys, type IdKeys } from "./docx-features.js";

export { keyOf, SHALLOW };

export interface InsideEdit {
  part: string;
  element: string;
  changed?: string[];
  append?: boolean;
}

interface Items {
  /** key -> shell text */
  shells: Map<string, string>;
  /** key -> element (for txBody pairs) */
  els: Map<string, XmlElementSpan>;
  /** key -> key of the enclosing item */
  parent: Map<string, string>;
  root: string;
  dup: string[];
  /** key -> its keyed children in document order. */
  kids: Map<string, string[]>;
}

/** Keys that repeat per shape are scoped by the enclosing item: "shape:4/txBody", "shape:3/tc:0:1/txBody". */
const SCOPED = new Set(["xfrm", "txBody"]);
const scoped = (k: string) => SCOPED.has(k) || k.startsWith("tc:");

/**
 * Shell of the declared element: its text with every keyed item replaced by
 * a marker. Markers of allowed items (or of items inside an allowed item) are
 * dropped, so those items may also appear, vanish or move.
 */
function collect(idx: XmlIndex, root: XmlElementSpan, isAllowed: (k: string, parent: string | undefined) => boolean): Items {
  const shells = new Map<string, string>();
  const els = new Map<string, XmlElementSpan>();
  const parent = new Map<string, string>();
  const dup: string[] = [];
  const kids = new Map<string, string[]>();
  const shellOf = (el: XmlElementSpan, owner: string | undefined): string => {
    let out = "";
    let at = el.start;
    for (const c of idx.children(el)) {
      out += idx.text.slice(at, c.start);
      const k0 = keyOf(idx, c);
      if (k0) {
        const k = scoped(k0) && owner ? `${owner}/${k0}` : k0;
        if (shells.has(k)) dup.push(k);
        if (owner) parent.set(k, owner);
        kids.set(owner ?? "", [...(kids.get(owner ?? "") ?? []), k]);
        shells.set(k, shellOf(c, k));
        els.set(k, c);
        if (!isAllowed(k, owner)) out += `\u0001${k}\u0001`;
      } else out += shellOf(c, owner);
      at = c.end;
    }
    return out + idx.text.slice(at, el.end);
  };
  // "<p:spPr/>" and "<p:spPr></p:spPr>" are the same element: an edit that adds a
  // first (declared) child must not count as a change of the element itself.
  // ... and so are nested ones: `<sheetData/>` that gains its first (keyed) row (review 6 sweep).
  const norm = (x: string) => insignificant(x.replace(/<([\w:.-]+)((?:\s[^<>]*?)?)\s*\/>/g, "<$1$2></$1>").replace(/(<[^<>]*?)\s+>/g, "$1>"));
  const root0 = norm(shellOf(root, undefined)); // fills shells
  for (const [k, v] of shells) shells.set(k, norm(v));
  return { shells, els, parent, root: root0, dup, kids };
}

/** Property elements and atoms of a text body, by byte text (endParaRPr read as rPr). */
function textBodyParts(idx: XmlIndex, tb: XmlElementSpan): { props: string[]; atoms: string[] } {
  const props: string[] = [], atoms: string[] = [];
  const norm = (s: string) => s.replace(/^<a:endParaRPr\b/, "<a:rPr").replace(/<\/a:endParaRPr>$/, "</a:rPr>");
  for (const p of idx.children(tb).filter((c) => c.name === "a:p")) {
    for (const c of idx.children(p)) {
      if (c.name === "a:pPr" || c.name === "a:endParaRPr") props.push(norm(idx.text.slice(c.start, c.end)));
      else if (c.name === "a:r") {
        for (const rc of idx.children(c)) if (rc.name === "a:rPr") props.push(idx.text.slice(rc.start, rc.end));
      } else {
        atoms.push(idx.text.slice(c.start, c.end));
        // Review 11, finding 7: a line break's own a:rPr is an original property too (PowerPoint
        // writes ones no run uses), so a kept a:br is not "not copied".
        if (c.name === "a:br") for (const rc of idx.children(c)) if (rc.name === "a:rPr") props.push(idx.text.slice(rc.start, rc.end));
      }
    }
  }
  return { props, atoms };
}

/**
 * A paragraph's text for pairing paragraphs inside a hunk (a23, paragraphs.ts): its w:t /
 * w:delText / a:t contents, and one character for each tab, break and object (a picture-only
 * paragraph has text too).
 */
const OBJECT = new Set(["w:tab", "w:br", "w:cr", "w:sym", "w:drawing", "w:pict", "w:object", "a:br"]);
function plainText(idx: XmlIndex, p: XmlElementSpan): string {
  let out = "";
  for (let k = p.index + 1; k < idx.elements.length && idx.elements[k]!.start < p.end; k++) {
    const e = idx.elements[k]!;
    if (!e.selfClosing && (e.name === "w:t" || e.name === "w:delText" || e.name === "a:t")) out += idx.text.slice(e.contentStart, e.contentEnd);
    else if (OBJECT.has(e.name)) out += "\ufffc";
  }
  return out;
}

function checkTextBody(oi: XmlIndex, oe: XmlElementSpan, si: XmlIndex, se: XmlElementSpan, keys: readonly string[]): string[] {
  // f1: a declared format action (`fmt`) is read with the format-button properties cut out (pptx-format.ts).
  const problems: string[] = [];
  // Review 13, finding 1: the format frees the paragraphs it is declared on (p:<n>, p:+<k>), not the
  // whole body: read as they are, the other paragraphs still pair byte for byte.
  const scopeProblems = (a: XmlIndex, ae: XmlElementSpan, b: XmlIndex, be: XmlElementSpan) => {
    const allowed = new Set<number>();
    let added = 0;
    for (const k of keys) {
      const m = /^p:(\+)?(\d+)$/.exec(k);
      if (m) (m[1] ? (added += Number(m[2])) : allowed.add(Number(m[2])));
    }
    const po = a.children(ae).filter((c) => c.name === "a:p"), ps = b.children(be).filter((c) => c.name === "a:p");
    return alignParagraphs(po.map((p) => a.text.slice(p.start, p.end)), ps.map((p) => b.text.slice(p.start, p.end)), (i) => allowed.has(i), added, (i) => `p:${i}`, { o: po.map((p) => plainText(a, p)), s: ps.map((p) => plainText(b, p)) }).problems.map((x) => `format outside its paragraphs: ${x}`);
  };
  const fmtKey = keys.find((k) => k === "fmt" || k.startsWith("fmt@"));
  if (fmtKey) {
    problems.push(...scopeProblems(oi, oe, si, se));
    if (fmtKey !== "fmt") problems.push(...runScope(oi, oe, si, se, fmtKey.slice(4)));
    ({ oi, oe, si, se } = formatFree(oi, oe, si, se));
  }
  // Paragraphs (review 2, P2): an original a:p without a byte-identical partner
  // needs p:<n> (n = its index among the body's a:p in the original); saved
  // paragraphs without a partner number at most the declared ones plus p:+<k>.
  const allowed = new Set<number>();
  let added = 0;
  for (const k of keys) {
    const m = /^p:(\+)?(\d+)$/.exec(k);
    if (m) (m[1] ? (added += Number(m[2])) : allowed.add(Number(m[2])));
  }
  const po = oi.children(oe).filter((c) => c.name === "a:p"), ps = si.children(se).filter((c) => c.name === "a:p");
  const al = alignParagraphs(po.map((p) => oi.text.slice(p.start, p.end)), ps.map((p) => si.text.slice(p.start, p.end)), (i) => allowed.has(i), added, (i) => `p:${i}`, { o: po.map((p) => plainText(oi, p)), s: ps.map((p) => plainText(si, p)) });
  problems.push(...al.problems);
  // A changed or new paragraph keeps the a:pPr of the paragraph it replaces (a new one: of a neighbour); a dropped one counts (review 3, PN2).
  const aPPr = (idx: XmlIndex, p: XmlElementSpan) => {
    const e = idx.children(p).find((c) => c.name === "a:pPr");
    return e ? idx.text.slice(e.start, e.end) : "";
  };
  const badPPr = al.hunks.flatMap((h) => h.s).filter((j) => {
    const src = al.from(j);
    return src.length > 0 && !src.some((i) => aPPr(oi, po[i]!) === aPPr(si, ps[j]!));
  });
  if (badPPr.length) problems.push(`${badPPr.length} paragraphs whose a:pPr is not the one of the paragraph they replace, e.g. ${aPPr(si, ps[badPPr[0]!]!) || "(a:pPr removed)"}`);
  // Review 6, finding 18: paragraphs joined into fewer keep the first one's a:pPr (as PowerPoint does).
  const badJoin = al.hunks.filter((h) => h.s.length > 0 && h.s.length < h.o.length && aPPr(si, ps[h.s[0]!]!) !== aPPr(oi, po[h.o[0]!]!));
  if (badJoin.length) problems.push(`${badJoin.length} joined paragraphs do not keep the first paragraph's a:pPr, e.g. ${aPPr(si, ps[badJoin[0]!.s[0]!]!) || "(a:pPr removed)"}`);
  // ... and stay in place, in order, next to their text; a:br too (review 5, finding 5).
  for (const h of al.hunks) for (const p of pptxMarkerProblems(oi, h.o.map((i) => po[i]!), si, h.s.map((j) => ps[j]!))) if (!problems.includes(p)) problems.push(p);
  // Fields and hyperlinks are kept, with their type, id and r:id (review 4, finding 5).
  const mark = (idx: XmlIndex, e: XmlElementSpan) => `${e.name} ${Object.entries(e.attributes).sort().map(([k, v]) => `${k}=${v}`).join(" ")}`;
  // Adjacent runs with the same link are one link (lossless.md; review 7, finding 9: a Delete inside a link run splits it).
  const runLinks = (idx: XmlIndex, r: XmlElementSpan | undefined) => {
    const rpr = r?.name === "a:r" ? idx.children(r).find((k) => k.name === "a:rPr") : undefined;
    return rpr ? idx.children(rpr).filter((k) => /^a:hlink(Click|MouseOver)$/.test(k.name)).map((k) => mark(idx, k)).join(" ") : "";
  };
  const runText = (idx: XmlIndex, r: XmlElementSpan) => idx.children(r).filter((k) => k.name === "a:t" && !k.selfClosing).map((k) => idx.text.slice(k.contentStart, k.contentEnd)).join("");
  // Link -> the texts of the original's runs that carry it.
  const origLinked = new Map<string, string[]>();
  for (const r of oi.elements.filter((e) => e.name === "a:r" && e.start > oe.start && e.end < oe.end)) {
    const l = runLinks(oi, r);
    if (l) origLinked.set(l, [...(origLinked.get(l) ?? []), runText(oi, r)]);
  }
  // Enter inside an original link run of text T: one paragraph keeps T's head, the next its tail.
  // shortcut: a tail under 3 characters (Enter just before the link's end) is not recognised; it FAILs.
  // Review 10, finding 11: or the head ends the paragraph with T's start and the tail ends with
  // T's rest, after text typed at the start of the new paragraph (the typed text takes the link).
  const splitLink = (l: string, head: string, tail: string) =>
    (origLinked.get(l) ?? []).some((t) => {
      for (let k = 1; k <= t.length - Math.min(3, t.length - 1); k++) if (head.includes(t.slice(0, k)) && tail.includes(t.slice(k))) return true;
      for (let k = 1; k < t.length; k++) if (head.endsWith(t.slice(0, k)) && tail.endsWith(t.slice(k))) return true;
      return false;
    });
  const pptMarks = (idx: XmlIndex, tb: XmlElementSpan, saved: boolean) =>
    idx.elements
      .filter((e) => /^a:(fld|hlinkClick|hlinkMouseOver)$/.test(e.name) && e.start > tb.start && e.end < tb.end)
      .filter((e) => {
        const r = idx.elements[idx.elements[e.parent]?.parent ?? -1];
        if (r?.name !== "a:r") return true;
        const para = idx.elements[r.parent]!;
        const sib = idx.children(para).filter((k) => k.name !== "a:pPr");
        const prev = sib[sib.indexOf(r) - 1];
        if (prev) return runLinks(idx, prev) !== runLinks(idx, r);
        // ... and so is a link that Enter split: the last run of the paragraph before and the
        // first of this one, when they hold the head and the tail of an original link run's text.
        if (!saved || para.name !== "a:p") return true;
        const ps = idx.children(idx.elements[para.parent]!).filter((k) => k.name === "a:p");
        const before = ps[ps.indexOf(para) - 1];
        const last = before ? idx.children(before).filter((k) => k.name !== "a:endParaRPr").pop() : undefined;
        const l = runLinks(idx, r);
        return !(last?.name === "a:r" && runLinks(idx, last) === l && splitLink(l, runText(idx, last), runText(idx, r)));
      })
      .map((e) => mark(idx, e))
      .sort();
  const mo = pptMarks(oi, oe, false), ms = pptMarks(si, se, true);
  // Each saved one is an original one; one may go only with its deleted text (the marker rule above checks that: review 6, finding 5).
  const pool = [...mo];
  const extra = ms.filter((x) => {
    const i = pool.indexOf(x);
    if (i < 0) return true;
    pool.splice(i, 1);
    return false;
  });
  if (extra.length) problems.push(`fields or hyperlinks changed: ${[...pool.map((x) => `-${x}`), ...extra.map((x) => `+${x}`)].slice(0, 3).join(" ")}`);
  // Outside the paragraphs (bodyPr, lstStyle) nothing may change.
  const outside = (idx: XmlIndex, tb: XmlElementSpan) => {
    let out = "", at = tb.start;
    for (const c of idx.children(tb)) if (c.name === "a:p") { out += idx.text.slice(at, c.start); at = c.end; }
    return out + idx.text.slice(at, tb.end);
  };
  if (insignificant(outside(oi, oe)) !== insignificant(outside(si, se))) problems.push("bodyPr/lstStyle changed");
  const o = textBodyParts(oi, oe), s = textBodyParts(si, se);
  // A run's rPr may also be an original one without its hyperlink (Enter at the end of a link).
  const unlink = (x: string) => x.replace(/<a:hlink(Click|MouseOver)\b[^>]*\/>|<a:hlink(Click|MouseOver)\b[^>]*>[\s\S]*?<\/a:hlink(Click|MouseOver)>/g, "");
  const op = new Set([...o.props, ...o.props.map(unlink)]), oa = new Set(o.atoms);
  const badP = s.props.filter((x) => !op.has(x) && x !== "<a:rPr/>" && !/^<a:rPr\/?>$/.test(x));
  const badA = s.atoms.filter((x) => !oa.has(x) && !/^<a:br(\/>|>[\s\S]*<\/a:br>)$/.test(x));
  // a:br may be new (Shift+Enter) but its rPr must be a copy.
  for (const b of s.atoms.filter((x) => /^<a:br>/.test(x))) {
    const rpr = /^<a:br>([\s\S]*)<\/a:br>$/.exec(b)?.[1] ?? "";
    if (rpr && !op.has(rpr)) badP.push(rpr);
  }
  if (badP.length) problems.push(`${badP.length} property elements not copied from the original, e.g. ${badP[0]!.slice(0, 80)}`);
  if (badA.length) problems.push(`${badA.length} fields/atoms not in the original, e.g. ${badA[0]!.slice(0, 80)}`);
  // Runs aligned by their text: a run whose text is kept keeps its own rPr; a
  // new or edited run takes the rPr of a run it replaces, or of a run or end
  // mark of the paragraph it comes from (not of another paragraph: review 3, PN1).
  const ro = textBodyRuns(oi, oe), rs = textBodyRuns(si, se);
  const { hunks, pairs } = align(ro.map((r) => r.text), rs.map((r) => r.text));
  const kept = pairs.filter(([i, j]) => ro[i]!.rPr !== rs[j]!.rPr);
  if (kept.length) problems.push(`${kept.length} kept runs changed their rPr, e.g. "${ro[kept[0]![0]]!.text.slice(0, 30)}": ${rs[kept[0]![1]]!.rPr.slice(0, 60)}`);
  const endMark = (i: number) => {
    const e = oi.children(po[i]!).find((c) => c.name === "a:endParaRPr");
    return e ? oi.text.slice(e.start, e.end).replace(/^<a:endParaRPr\b/, "<a:rPr").replace(/<\/a:endParaRPr>$/, "</a:rPr>") : null;
  };
  let foreign = 0;
  for (const h of hunks) {
    const replaced = h.o.map((i) => ro[i]!.rPr);
    for (const j of h.s) {
      const paras = al.from(rs[j]!.para);
      const pool0 = [...replaced, ...ro.filter((r) => paras.includes(r.para)).map((r) => r.rPr), ...paras.map(endMark).filter((x): x is string => x !== null)];
      const pool = new Set([...pool0, ...pool0.map(unlink)]);
      if (!pool.has(rs[j]!.rPr) && !(pool.size === 0 && /^(<a:rPr\/?>)?$/.test(rs[j]!.rPr))) foreign++;
    }
  }
  if (foreign) problems.push(`${foreign} new or edited runs with an rPr of no run they replace and no run or end mark of their paragraph`);
  return problems;
}

/**
 * Review 13, finding 1: `fmt@<p.o-p.o>;…` (the selections a run format went to, positions as the editor counts
 * them: a run's characters, an atom one) lets run properties change on those characters only: every run
 * character outside them keeps its a:rPr byte for byte. shortcut: checked when the body's paragraph texts are
 * unchanged (a format-only edit); with text edits in the same body, the paragraph scope above is what holds.
 */
function runScope(oi: XmlIndex, oe: XmlElementSpan, si: XmlIndex, se: XmlElementSpan, spec: string): string[] {
  const ranges = spec.split(";").filter(Boolean).map((r) => {
    const m = /^(\d+)\.(\d+)-(\d+)\.(\d+)$/.exec(r);
    return m ? { a: [Number(m[1]), Number(m[2])] as const, b: [Number(m[3]), Number(m[4])] as const } : null;
  });
  if (ranges.some((r) => !r)) return [`fmt@${spec}: not a selection`];
  const chars = (idx: XmlIndex, tb: XmlElementSpan) =>
    idx.children(tb).filter((c) => c.name === "a:p").map((p) => {
      const out: { ch: string; rPr: string | null }[] = [];
      for (const it of idx.children(p)) {
        if (it.name === "a:r") {
          const rp = idx.children(it).find((k) => k.name === "a:rPr");
          const t = idx.children(it).filter((k) => k.name === "a:t" && !k.selfClosing).map((k) => idx.text.slice(k.contentStart, k.contentEnd)).join("");
          // UTF-16 units, as the editor's offsets count (an emoji is two).
          const d = unescapeXml(t);
          for (let k = 0; k < d.length; k++) out.push({ ch: d[k]!, rPr: rp ? idx.text.slice(rp.start, rp.end) : "" });
        } else if (it.name !== "a:pPr" && it.name !== "a:endParaRPr") out.push({ ch: "\ufffc", rPr: null });
      }
      return out;
    });
  const A = chars(oi, oe), B = chars(si, se);
  // Review 14, finding 3: the selections are in the saved body's positions (the editor moves them with the text
  // typed after the format), and each paragraph's kept characters pair with the original's by a character diff.
  // shortcut: a body whose paragraph count changed (Enter, a join) is held by the paragraph rules only; the editor
  // declares the whole body's format then (plain `fmt`).
  if (A.length !== B.length) return [];
  const inside = (p: number, o: number) => ranges.some((r) => (p > r!.a[0] || (p === r!.a[0] && o >= r!.a[1])) && (p < r!.b[0] || (p === r!.b[0] && o < r!.b[1])));
  let bad = 0;
  A.forEach((p, i) => {
    const q = B[i]!;
    for (const [x, y] of align(p.map((c) => c.ch), q.map((c) => c.ch)).pairs) if (p[x]!.rPr !== null && !inside(i, y) && p[x]!.rPr !== q[y]!.rPr) bad++;
  });
  return bad ? [`${bad} characters outside the formatted selection changed their a:rPr`] : [];
}

/** The runs of a text body in order: their text (a:t contents) and rPr bytes ("" when none). */
function textBodyRuns(idx: XmlIndex, tb: XmlElementSpan): { text: string; rPr: string; para: number }[] {
  const out: { text: string; rPr: string; para: number }[] = [];
  idx.children(tb).filter((c) => c.name === "a:p").forEach((p, para) => {
    for (const r of idx.children(p).filter((c) => c.name === "a:r")) {
      const kids = idx.children(r);
      const rp = kids.find((k) => k.name === "a:rPr");
      out.push({ text: kids.filter((k) => k.name === "a:t").map((k) => idx.text.slice(k.contentStart, k.contentEnd)).join(""), rPr: rp ? idx.text.slice(rp.start, rp.end) : "", para });
    }
  });
  return out;
}

/**
 * Compare inside one declared element. `oe`/`se` are the declared element in
 * the original and saved part (same start offset). Returns problems; empty = ok.
 */
/** Leaf paragraphs (no w:p inside) of a subtree, in document order. */
function leafParas(idx: XmlIndex, root: XmlElementSpan): XmlElementSpan[] {
  const ps = idx.elements.filter((e) => e.name === "w:p" && e.start >= root.start && e.end <= root.end);
  return ps.filter((p) => !ps.some((q) => q !== p && q.start > p.start && q.end < p.end));
}

/** Paragraphs that hold other paragraphs (the anchor of a text box), in document order. */
export function hostParas(idx: XmlIndex, root: XmlElementSpan): XmlElementSpan[] {
  const ps = idx.elements.filter((e) => e.name === "w:p" && e.start >= root.start && e.end <= root.end);
  return ps.filter((p) => ps.some((q) => q !== p && q.start > p.start && q.end < p.end));
}

/** Text of `root` with each span in `cut` (sorted, outermost first) replaced by one marker (spans in `drop`: by nothing). */
function cutOut(idx: XmlIndex, root: XmlElementSpan, cut: XmlElementSpan[], drop?: ReadonlySet<XmlElementSpan>): string {
  let out = "", at = root.start;
  for (const p of cut) {
    if (p.start < at) continue; // inside a span already cut
    out += idx.text.slice(at, p.start) + (drop?.has(p) ? "" : "\u0001");
    at = p.end;
  }
  return (out + idx.text.slice(at, root.end)).replace(/\u0001+/g, "\u0001");
}

const OBJECTS = new Set(["w:drawing", "w:pict", "w:object", "mc:AlternateContent"]);
/** The outermost drawing objects of a host paragraph, each with its leaf paragraphs cut out. */
function objectsOf(idx: XmlIndex, host: XmlElementSpan): string[] {
  const objs = idx.elements.filter((e) => OBJECTS.has(e.name) && e.start > host.start && e.end < host.end);
  const leaves = leafParas(idx, host);
  return objs.filter((o) => !objs.some((q) => q !== o && q.start < o.start && o.end < q.end)).map((o) => cutOut(idx, o, leaves.filter((p) => p.start > o.start && p.end < o.end)));
}

/** A row's shell for comparing an added row with the last original one (c6.md R7). */
function rowShell(idx: XmlIndex, tr: XmlElementSpan): string {
  // A nested table in a cell is cell content, like its paragraphs: a new row's cell holds
  // one empty paragraph whatever the last row's cell held (review 6, finding 17).
  const nested = idx.elements.filter((e) => e.name === "w:tbl" && e.start > tr.start && e.end < tr.end);
  const cut = [...nested, ...leafParas(idx, tr).filter((p) => !nested.some((n) => p.start > n.start && p.end < n.end))].sort((a, b) => a.start - b.start);
  // Indented XML: the whitespace between tags is not shape (review 8, finding 9).
  return insignificant(cutOut(idx, tr, cut)
    .replace(/<w:vMerge\b[^>]*\/>|<w:vMerge\b[^>]*>[\s\S]*?<\/w:vMerge>/g, "")
    .replace(/\s+w14:(paraId|textId)="[^"]*"/g, ""));
}

/**
 * Markers whose count, ids and instructions a paragraph edit must keep:
 * comments, bookmarks, revisions (insert, delete, move, formatting), fields,
 * hyperlinks, note references, content controls (review 3, finding 6).
 */
const MARKERS = new Set([
  "w:commentRangeStart", "w:commentRangeEnd", "w:commentReference", "w:bookmarkStart", "w:bookmarkEnd",
  "w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:moveFromRangeStart", "w:moveFromRangeEnd", "w:moveToRangeStart", "w:moveToRangeEnd", "w:rPrChange", "w:pPrChange",
  "w:fldChar", "w:fldSimple", "w:instrText", "w:hyperlink", "w:footnoteReference", "w:endnoteReference", "w:sdt",
]);
/** Elements whose whole text is the marker (the old properties of a formatting revision, a field instruction). */
const WHOLE = new Set(["w:rPrChange", "w:pPrChange", "w:instrText"]);
function wordMarkers(idx: XmlIndex, root: XmlElementSpan, skip: (idx: XmlIndex, e: XmlElementSpan) => boolean = () => false): string[] {
  // A paragraph mark's own revision (w:pPr/w:rPr/w:ins …) may be lost (lossless.md: a mark
  // may lose w:ins/w:del/w:moveFrom/w:moveTo); it is not counted here (review 6, finding 15).
  const markRev = (e: XmlElementSpan) => {
    const rpr = idx.elements[e.parent];
    return /^w:(ins|del|moveFrom|moveTo)$/.test(e.name) && rpr?.name === "w:rPr" && idx.elements[rpr.parent]?.name === "w:pPr";
  };
  const all = idx.elements
    .filter((e) => MARKERS.has(e.name) && e.start >= root.start && e.end <= root.end && !markRev(e) && !skip(idx, e))
    // A formatting revision is copied, with a new w:id, into each piece of a run that a
    // format change cuts (review 6, finding 15): compared without its id, counted once.
    .map((e) => (WHOLE.has(e.name) ? idx.text.slice(e.start, e.end).replace(/^(<w:(?:rPr|pPr)Change\b[^>]*?)\s+w:id="[^"]*"/, "$1") : `${e.name} ${Object.entries(e.attributes).sort().map(([k, v]) => `${k}=${v}`).join(" ")}`));
  // A hyperlink split by Enter is one link in two paragraphs (review 6, finding 9): count
  // each distinct hyperlink once; the marker rule (word-markers.ts) checks where they are.
  const once = (x: string) => x.startsWith("w:hyperlink ") || x.startsWith("<w:rPrChange");
  return [...new Set(all.filter(once)), ...all.filter((x) => !once(x))].sort();
}

/**
 * Word's revisions share one id space (review 7, finding 2): an insertion, a deletion, a
 * move and every *PrChange or cell revision of the part. Ids used twice that the original
 * does not repeat (review 6, finding 15). Range starts and ends pair by id and are not counted.
 */
const REVISIONS = /^w:(ins|del|moveFrom|moveTo|rPrChange|pPrChange|sectPrChange|tblPrChange|tblPrExChange|tblGridChange|trPrChange|tcPrChange|numberingChange|cellIns|cellDel|cellMerge)$/;
function duplicateRevisionIds(oi: XmlIndex, _oe: XmlElementSpan, si: XmlIndex, _se: XmlElementSpan): string[] {
  const ids = (idx: XmlIndex) => idx.elements.filter((e) => REVISIONS.test(canonicalName(idx, e)) && e.attributes["w:id"] !== undefined).map((e) => e.attributes["w:id"]!);
  const dup = (v: string[]) => {
    const seen = new Set<string>(), out = new Set<string>();
    for (const x of v) (seen.has(x) ? out : seen).add(x);
    return out;
  };
  const was = dup(ids(oi));
  return [...dup(ids(si))].filter((x) => !was.has(x));
}

/** A paragraph's text as the editor counts it: w:t, w:tab / w:ptab as a tab, w:br / w:cr as a line break, w:sym as one character. */
function wordText(idx: XmlIndex, p: XmlElementSpan): string {
  let s = "";
  for (let k = p.index + 1; k < idx.elements.length && idx.elements[k]!.start < p.end; k++) {
    const e = idx.elements[k]!;
    if (e.name === "w:t") s += idx.text.slice(e.contentStart, e.contentEnd);
    else if (e.name === "w:tab" || e.name === "w:ptab") {
      // a w:tab inside w:tabs (paragraph properties) is a tab stop, not text
      if (idx.elements[e.parent]?.name !== "w:tabs") s += "\t";
    } else if (e.name === "w:br" || e.name === "w:cr") s += "\n";
    else if (e.name === "w:sym") s += "\ufffc";
  }
  return s;
}

/** A run's properties ("" when none) and what is left of the run without them. */
function wordRuns(idx: XmlIndex, p: XmlElementSpan): { text: string; rPr: string }[] {
  return idx.elements
    .filter((e) => e.name === "w:r" && e.start > p.start && e.end < p.end)
    .map((r) => {
      const rp = idx.children(r).find((c) => c.name === "w:rPr");
      const all = idx.text.slice(r.start, r.end);
      return rp ? { rPr: idx.text.slice(rp.start, rp.end), text: all.slice(0, rp.start - r.start) + all.slice(rp.end - r.start) } : { rPr: "", text: all };
    });
}
const directPPr = (idx: XmlIndex, p: XmlElementSpan) => {
  const e = idx.children(p).find((c) => c.name === "w:pPr");
  return e ? idx.text.slice(e.start, e.end) : "";
};
/** Empty property elements are the same as none (review 12, finding 7: `<w:rPr />` too). */
const bare = (x: string) => (/^<w:[rp]Pr\s*(\/>|>\s*<\/w:[rp]Pr>)$/.test(x) ? "" : x);
// What a format key frees (rpr: B/I/U, ppr: w:numPr, f3 rp:/pp: one property): docx-features.ts.
// A w:rPrChange copied into the pieces of a cut run gets a new w:id (review 6, finding 15).
const normR = (x: string, free: Freed) => bare(stripRPr(x, free).replace(/(<w:rPrChange\b[^>]*?)\s+w:id="[^"]*"/, "$1"));
const normP = (x: string, free: Freed) => bare(stripPPr(x, free));
const union = (a: Freed, b: Freed) => new Set([...a, ...b]);

/**
 * DOCX properties, per saved paragraph that has no byte-identical partner
 * (review 3, findings 3 and 4): its w:pPr ("" when none, so a dropped pPr
 * counts) is one of the paragraphs it replaces (a new one: its neighbours'),
 * a w:pPr may lose its w:sectPr; runs are aligned by their content without
 * properties, a kept run keeps its own w:rPr, an edited or new run has the
 * w:rPr of a run or paragraph mark of the paragraphs it replaces (a mark may
 * lose its revision marks). rpr:p:<n> lets only w:b/w:i/w:u differ, and only
 * in the paragraph that replaces n; ppr:p:<n> lets only w:numPr differ;
 * rpr:+<k>/ppr:+<k> do the same for k new paragraphs.
 */
function wordProps(
  oi: XmlIndex, op: XmlElementSpan[], si: XmlIndex, sp: XmlElementSpan[], al: ParagraphAlignment, key: (i: number) => number,
  fk: FormatKeys, rowFrom: (j: number) => XmlElementSpan[] | null,
  hosts: XmlElementSpan[] = [], idk?: IdKeys,
): string[] {
  const bad: string[] = [];
  // f3 rev:<id>: a declared revision's records are left out on both sides, and a rejected one's old properties are in the pool.
  const revs = idk?.revs ?? new Set<string>();
  const nR = (x: string, f: Freed) => normR(dropDeclaredRevs(x, revs), f), nP = (x: string, f: Freed) => normP(dropDeclaredRevs(x, revs), f);
  for (const h of al.hunks)
    for (const j of h.s) {
      const row = rowFrom(j);
      // f3: a paragraph of a new table's cell has nothing to copy: no paragraph properties and no run properties (the plus keys aside).
      if (row && !row.length) {
        const fp = fk.plusP.reduce<Freed>((a, x) => union(a, x.free), new Set()), fr = fk.plusR.reduce<Freed>((a, x) => union(a, x.free), new Set());
        if (nP(directPPr(si, sp[j]!), fp)) bad.push(directPPr(si, sp[j]!));
        for (const r of wordRuns(si, sp[j]!)) if (nR(r.rPr, fr)) bad.push(r.rPr);
        continue;
      }
      // Review 11, finding 8: a body paragraph split from a declared text-box host takes the
      // host's own properties (not those of the text box's paragraphs around it).
      const inBox = (idx: XmlIndex, p: XmlElementSpan) => {
        for (let e = idx.elements[p.parent]; e; e = idx.elements[e.parent]) if (e.name === "w:txbxContent") return true;
        return false;
      };
      const src = row ?? [...al.from(j).map((i) => op[i]!), ...(inBox(si, sp[j]!) ? [] : hosts)];
      if (!src.length) continue;
      const ids = row ? [] : al.from(j).map(key);
      const linked = !!idk && (holdsDeclaredLink(si, sp[j]!, idk) || src.some((p) => holdsDeclaredLink(oi, p, idk)));
      let freeR: Freed = new Set([...ids.flatMap((n) => [...(fk.r.get(n) ?? [])]), ...(linked ? ["link"] : [])]), freeP: Freed = new Set(ids.flatMap((n) => [...(fk.p.get(n) ?? [])]));
      const pPr = directPPr(si, sp[j]!);
      // ... or lose its mark's revisions (a split's new mark: review 8, finding 12).
      const pPool = (free: Freed) => new Set(src.flatMap((p) => { const x = directPPr(oi, p), y = x.replace(/<w:sectPr\b[^>]*\/>|<w:sectPr\b[\s\S]*?<\/w:sectPr>/g, ""); return [x, y, dropMarkRevisions(x), dropMarkRevisions(y), ...rejectedProps(x, revs)].map((z) => nP(z, free)); }));
      if (!pPool(freeP).has(nP(pPr, freeP)) && al.surplus.has(j)) {
        const e = fk.plusP.find((x) => x.n > 0 && pPool(union(freeP, x.free)).has(nP(pPr, union(freeP, x.free))));
        if (e) (e.n--, (freeP = union(freeP, e.free)));
      }
      if (!pPool(freeP).has(nP(pPr, freeP))) bad.push(pPr || "(w:pPr removed)");
      const ro = src.flatMap((p) => wordRuns(oi, p)), rs = wordRuns(si, sp[j]!);
      const marks = src.flatMap((p) => idx2marks(oi, p));
      // The paragraph mark's format (R8) is for text typed where no run was: a new
      // paragraph, or a run that replaces none. An edited run keeps a run's format (review 3, N1).
      const rPool = (free: Freed, withMarks: boolean) => new Set([...ro.map((r) => r.rPr), ...ro.flatMap((r) => rejectedProps(r.rPr, revs)), ...(withMarks ? marks : [])].flatMap((x) => [nR(x, free), nR(x.replace(/<w:(ins|del|moveFrom|moveTo)\b[^>]*\/>/g, ""), free)]));
      const runsBad = (free: Freed) => {
        const out: string[] = [];
        // Runs pair on content and properties together, so of two runs with the same
        // text the one with the same format is the partner (review 5, docx-013); a run
        // whose format changed has no partner and must take a format from the pool.
        const { hunks } = align(ro.map((r) => `${r.text}\u0000${nR(r.rPr, free)}`), rs.map((r) => `${r.text}\u0000${nR(r.rPr, free)}`));
        for (const rh of hunks) {
          // A mark's format only in a new paragraph or one that had no run at all (review 4, R5).
          const pool = rPool(free, al.surplus.has(j) || ro.length === 0);
          for (const b of rh.s) if (!pool.has(nR(rs[b]!.rPr, free)) && !(idk && declaredRefRun(rs[b]!.text, idk))) out.push(rs[b]!.rPr || "(w:rPr removed)");
        }
        return out;
      };
      const had = new Set(src.flatMap((p) => propOrderIssues(oi, p)));
      bad.push(...propOrderIssues(si, sp[j]!).filter((x) => !had.has(x)).slice(0, 1));
      let rb = runsBad(freeR);
      if (rb.length && al.surplus.has(j)) {
        const e = fk.plusR.find((x) => x.n > 0 && !runsBad(union(freeR, x.free)).length);
        if (e) (e.n--, (rb = []));
      }
      bad.push(...rb.slice(0, 1));
    }
  return bad;
}
/** CT_PPr and CT_RPr child order (ECMA-376 Part 1, 17.3.1.26 and 17.3.2.28); review 5, finding 6. */
/** A w:pPr whose mark w:rPr loses its revisions (w:ins, w:del, w:moveFrom, w:moveTo), and the w:rPr when nothing is left. */
function dropMarkRevisions(pPr: string): string {
  return pPr.replace(/<w:rPr\b[^>]*>[\s\S]*?<\/w:rPr>/, (r) => r.replace(/<w:(ins|del|moveFrom|moveTo)\b[^>]*?(\/>|>[\s\S]*?<\/w:\1>)/g, "").replace(/^<w:rPr>\s*<\/w:rPr>$/, ""));
}

const PPR_ORDER = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange"].map((n) => "w:" + n);
const RPR_ORDER = ["ins", "del", "moveFrom", "moveTo", "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath", "rPrChange"].map((n) => "w:" + n);
/** Property elements of a paragraph whose known children are out of schema order, or an ilvl outside 0-8. */
function propOrderIssues(idx: XmlIndex, p: XmlElementSpan): string[] {
  const out: string[] = [];
  for (const e of idx.elements.filter((x) => (x.name === "w:pPr" || x.name === "w:rPr") && x.start > p.start && x.end < p.end)) {
    const order = e.name === "w:pPr" ? PPR_ORDER : RPR_ORDER;
    const ks = idx.children(e).map((c) => order.indexOf(c.name)).filter((k) => k >= 0);
    if (ks.some((k, i) => i > 0 && k < ks[i - 1]!)) out.push(`${e.name} children out of schema order`);
  }
  for (const l of idx.elements.filter((x) => x.name === "w:ilvl" && x.start > p.start && x.end < p.end)) {
    const v = Number(l.attributes["w:val"]);
    if (!(Number.isInteger(v) && v >= 0 && v <= 8)) out.push(`w:ilvl ${l.attributes["w:val"]} outside 0-8`);
  }
  return out;
}

/** The paragraph mark's run properties (w:pPr/w:rPr; "" when the mark has none, which typed text may take too). */
function idx2marks(idx: XmlIndex, p: XmlElementSpan): string[] {
  const pPr = idx.children(p).find((c) => c.name === "w:pPr");
  const r = pPr ? idx.children(pPr).find((c) => c.name === "w:rPr") : undefined;
  return [r ? idx.text.slice(r.start, r.end) : ""];
}

/**
 * Review 8, finding 5: what sits between the blocks (paragraphs, tables, content
 * controls) of the declared element stays between the same ones. Blocks are paired by
 * their bytes (Myers' diff); a changed block takes the label of its hunk, so a join
 * of two paragraphs is one block on both sides. Returns the first moved sibling's name.
 */
function movedBetweenBlocks(oi: XmlIndex, oe: XmlElementSpan, si: XmlIndex, se: XmlElementSpan): string | null {
  const BLOCK = /^w:(p|tbl|sdt|customXml|sectPr)$/;
  const kids = (idx: XmlIndex, e: XmlElementSpan) => idx.children(e);
  const ob = kids(oi, oe).filter((c) => BLOCK.test(c.name)), sb = kids(si, se).filter((c) => BLOCK.test(c.name));
  // Only a block container (w:body, w:tc, a header …) has paragraphs to sit between.
  if (!ob.some((c) => c.name === "w:p") || oe.name === "w:p") return null;
  const src = (idx: XmlIndex, c: XmlElementSpan) => idx.text.slice(c.start, c.end);
  const al = align(ob.map((c) => src(oi, c)), sb.map((c) => src(si, c)));
  const lo = new Map<XmlElementSpan, string>(), ls = new Map<XmlElementSpan, string>();
  al.pairs.forEach(([i, j], n) => (lo.set(ob[i]!, `P${n}`), ls.set(sb[j]!, `P${n}`)));
  // A hunk with blocks on one side only (a paragraph added or deleted) joins the block before
  // or the one after it: the one whose w:pPr it has (Enter at the end of a paragraph adds a
  // block shaped like it, Enter at the start one shaped like the next: review 9, finding 4);
  // when both or neither fit, either may be right, and both are tried.
  const pPr = (idx: XmlIndex, c: XmlElementSpan) => {
    const e = c.name === "w:p" ? idx.children(c).find((k) => k.name === "w:pPr") : undefined;
    return e ? idx.text.slice(e.start, e.end) : "";
  };
  const choices: { side: "o" | "s"; blocks: XmlElementSpan[]; labels: string[] }[] = [];
  al.hunks.forEach((h, n) => {
    if (h.o.length && h.s.length) {
      h.o.forEach((i) => lo.set(ob[i]!, `H${n}`));
      h.s.forEach((j) => ls.set(sb[j]!, `H${n}`));
      return;
    }
    const [idx, bs, side] = h.o.length ? [oi, h.o.map((i) => ob[i]!), "o" as const] : [si, h.s.map((j) => sb[j]!), "s" as const];
    const prev = h.before >= 0 ? ob[h.before]! : undefined, next = h.after >= 0 ? ob[h.after]! : undefined;
    const cand: [string, XmlElementSpan | undefined][] = [[prev ? lo.get(prev)! : "^", prev], [next ? lo.get(next)! : "$", next]];
    const fit = cand.filter(([, nb]) => nb && bs.every((x) => pPr(idx, x) === pPr(oi, nb)));
    choices.push({ side, blocks: bs, labels: (fit.length === 1 ? fit : cand).map(([l]) => l) });
  });
  const stream = (idx: XmlIndex, e: XmlElementSpan, label: Map<XmlElementSpan, string>) => {
    const out: string[] = [];
    for (const c of kids(idx, e)) {
      const l = label.get(c) ?? src(idx, c);
      if (out[out.length - 1] !== l) out.push(l);
    }
    return out;
  };
  // shortcut: up to 2^8 combinations of the one-sided hunks; past that each joins the block before it.
  const n = choices.length <= 8 ? 1 << choices.length : 1;
  let a: string[] = [], b: string[] = [];
  for (let m = 0; m < n; m++) {
    choices.forEach((c, k) => {
      const l = c.labels[(m >> k) & 1] ?? c.labels[0]!;
      for (const x of c.blocks) (c.side === "o" ? lo : ls).set(x, l);
    });
    a = stream(oi, oe, lo);
    b = stream(si, se, ls);
    if (a.join("\u0001") === b.join("\u0001")) return null;
  }
  const first = a.find((x, k) => x !== b[k] && x.startsWith("<")) ?? b.find((x, k) => x !== a[k] && x.startsWith("<")) ?? "";
  return /^<([\w.:-]+)/.exec(first)?.[1] ? `<${/^<([\w.:-]+)/.exec(first)![1]}>` : "a body-level element";
}

/**
 * Review 10, finding 8: which saved paragraph of a block carries each original paragraph's
 * mark (by position in the block; -1: none). The texts are aligned character by character with
 * a paragraph boundary as one character: an original paragraph's mark goes where its boundary
 * lands, the last one's to the block's last paragraph; a boundary with no partner (a join) goes
 * to the saved paragraph holding the last kept character before it, else to the last.
 */
export function markCarriers(o: readonly string[], s: readonly string[]): number[] {
  if (!o.length || !s.length) return o.map(() => -1);
  const SEP = "\u2029";
  const a: string[] = [], b: string[] = [], sepAt: number[] = [], paraOfB: number[] = [];
  o.forEach((t, k) => (a.push(...t), k < o.length - 1 && (sepAt.push(a.length), a.push(SEP))));
  s.forEach((t, k) => {
    for (const ch of t) (b.push(ch), paraOfB.push(k));
    if (k < s.length - 1) (b.push(SEP), paraOfB.push(k));
  });
  const to = new Map(align(a, b).pairs);
  return o.map((_, k) => {
    if (k === o.length - 1) return s.length - 1;
    for (let x = sepAt[k]!; x > (k ? sepAt[k - 1]! : -1); x--) {
      const y = to.get(x);
      if (y !== undefined) return paraOfB[y]!;
    }
    return s.length - 1;
  });
}

function checkWordParagraphs(oi: XmlIndex, oe: XmlElementSpan, si: XmlIndex, se: XmlElementSpan, ed: InsideEdit): string[] {
  const all = leafParas(oi, oi.elements[0]!); // numbering is over the whole part
  const op = leafParas(oi, oe), sp = leafParas(si, se);
  const allowed = new Set<number>();
  const hostKeys = new Set<number>();
  // Formatting keys (c6.md): rpr:/ppr: on an original paragraph (rpr:p:<n>), or +<k> new ones.
  const fk: FormatKeys = { r: new Map(), p: new Map(), whole: new Map(), ranges: new Map(), plusR: [], plusP: [] };
  const ids = readIdKeys(ed.changed ?? []), skip = declaredMarker(ids), revDeclared = markRevDeclared(ids.revs);
  // f3 table operations: replayed and compared (docx-tables.ts); the tables they touch are cut out of the outside check.
  const tplan = planTables(oi, oe, si, se, readTableKeys(ed.changed ?? []));
  const rows = new Map<number, number>();
  let added = 0;
  for (const k of ed.changed ?? []) {
    const h = /^host:(\d+)$/.exec(k);
    if (h) hostKeys.add(Number(h[1]));
    readFormatKey(k, fk);
    const t = /^tbl:(\d+)\/tr:\+(\d+)$/.exec(k);
    if (t) rows.set(Number(t[1]), (rows.get(Number(t[1])) ?? 0) + Number(t[2]));
    const m = /^p:(\+)?(\d+)$/.exec(k);
    if (!m) continue;
    if (m[1]) added += Number(m[2]);
    else allowed.add(Number(m[2]));
  }
  // Review 6, finding 12: a paragraph declared only by rpr:p:<n> / ppr:p:<n> (a format or
  // list action and nothing else) may change, but its text must not.
  const formatOnly = new Set([...fk.r.keys(), ...fk.p.keys()].filter((n) => !allowed.has(n)));
  for (const n of formatOnly) allowed.add(n);
  // A declared single paragraph is itself the changed one.
  if (oe.name === "w:p" && op.length === 1 && op[0] === oe) allowed.add(all.indexOf(oe));
  const text = (idx: XmlIndex, e: XmlElementSpan) => idx.text.slice(e.start, e.end);
  const problems: string[] = [];
  // R6: a declared host paragraph's own content may change; its drawing objects
  // (text boxes, with their paragraphs cut out) must stay byte-identical, in order.
  const allHosts = hostParas(oi, oi.elements[0]!);
  const oh = hostParas(oi, oe), sh = hostParas(si, se);
  const cutO: XmlElementSpan[] = [], cutS: XmlElementSpan[] = [];
  if (hostKeys.size) {
    if (oh.length !== sh.length) {
      // Review 11, finding 8: declared hosts joined (Delete at the end, a cross-paragraph delete):
      // every undeclared host stays byte-identical, and the saved hosts left over hold the
      // declared ones' drawings, byte for byte and in order.
      const left = [...sh];
      let ok = true;
      oh.forEach((h, n) => {
        if (hostKeys.has(allHosts.indexOf(h))) return void cutO.push(h);
        const k = left.findIndex((x) => text(si, x) === text(oi, h));
        if (k < 0) ok = false;
        else left.splice(k, 1);
      });
      cutS.push(...left);
      if (!ok || JSON.stringify(cutO.flatMap((h) => objectsOf(oi, h))) !== JSON.stringify(cutS.flatMap((h) => objectsOf(si, h)))) problems.push(`text-box anchor paragraphs: ${oh.length} -> ${sh.length}, and not by joining the declared ones`);
    } else
      oh.forEach((h, i) => {
        const n = allHosts.indexOf(h);
        if (!hostKeys.has(n)) return;
        cutO.push(h);
        cutS.push(sh[i]!);
        if (JSON.stringify(objectsOf(oi, h)) !== JSON.stringify(objectsOf(si, sh[i]!))) problems.push(`host:${n}: its text box or drawing changed`);
      });
  }
  // R7: tbl:<t>/tr:+<k>: table t (among the original part's w:tbl) gains k rows
  // at its end, each shaped like its last original row (w:vMerge and w14 ids
  // aside), holding only new paragraphs.
  const newRows = new Set<XmlElementSpan>();
  const lastRow = new Map<XmlElementSpan, XmlElementSpan>();
  if (rows.size) {
    const allT = oi.elements.filter((e) => e.name === "w:tbl");
    const inO = allT.filter((e) => e.start >= oe.start && e.end <= oe.end);
    const inS = si.elements.filter((e) => e.name === "w:tbl" && e.start >= se.start && e.end <= se.end);
    for (const [t, k] of rows) {
      const ot = allT[t], i = ot ? inO.indexOf(ot) : -1;
      const st = i >= 0 && inO.length === inS.length ? inS[i] : undefined;
      if (!ot || !st) {
        problems.push(`tbl:${t}: no such table in the declared element`);
        continue;
      }
      const ors = oi.children(ot).filter((c) => c.name === "w:tr"), srs = si.children(st).filter((c) => c.name === "w:tr");
      if (srs.length !== ors.length + k || !ors.length) {
        problems.push(`tbl:${t}: ${ors.length} -> ${srs.length} rows, declared +${k}`);
        continue;
      }
      // Review 3, finding 7: every original row stays in its place, shaped as before.
      ors.forEach((r, n) => {
        if (cutOut(oi, r, leafParas(oi, r)) !== cutOut(si, srs[n]!, leafParas(si, srs[n]!))) problems.push(`tbl:${t}: row ${n} changed or moved`);
      });
      const last = ors[ors.length - 1]!;
      for (const r of srs.slice(ors.length)) {
        if (rowShell(si, r) !== rowShell(oi, last)) problems.push(`tbl:${t}: an added row is not shaped like the last row`);
        newRows.add(r);
        lastRow.set(r, last);
      }
    }
  }
  // Outside the paragraphs (and the declared host paragraphs and rows) nothing may change.
  const spans = (ps: XmlElementSpan[], hs: XmlElementSpan[]) => [...ps, ...hs].sort((a, b) => a.start - b.start || b.end - a.end);
  problems.push(...tplan.problems);
  // The paragraphs of a row or column a table key deletes are the declared gone ones (identical rows are told apart by them).
  const notGone = tplan.gone.map((p) => all.indexOf(p)).filter((n) => n >= 0 && !allowed.has(n));
  if (notGone.length) problems.push(`a table key deletes cells whose paragraphs are not declared: p:${notGone[0]}`);
  if (insignificant(cutOut(oi, oe, spans(op, [...cutO, ...tplan.cutO]))) !== insignificant(cutOut(si, se, spans(sp, [...cutS, ...newRows, ...tplan.cutS]), newRows))) problems.push(`<${ed.element}> changed outside its paragraphs`);
  else {
    const moved = movedBetweenBlocks(oi, oe, si, se);
    if (moved) problems.push(`<${ed.element}>: ${moved} moved to between other paragraphs`);
  }
  // Paragraphs aligned by Myers' diff on their bytes: an original paragraph
  // with no byte-identical partner must be declared (p:<n>, n = index in the
  // original part); new paragraphs need p:+<k> (paragraphs.ts).
  const key = (i: number) => all.indexOf(op[i]!);
  // A paragraph in an added row is new (it takes no partner: review 3, N10) and
  // copies the last original row's paragraphs.
  const rowOf = (j: number) => [...newRows].find((r) => sp[j]!.start > r.start && sp[j]!.end < r.end) ?? (tplan.pool.has(sp[j]!) ? sp[j]! : undefined);
  const al = alignParagraphs(op.map((p) => text(oi, p)), sp.map((p, j) => (rowOf(j) ? `\u0003${j}` : text(si, p))), (i) => allowed.has(key(i)), added, (i) => `p:${key(i)}`, { o: op.map((p) => plainText(oi, p)), s: sp.map((p) => plainText(si, p)) });
  problems.push(...al.problems);
  const rowFrom = (j: number) => {
    const t = tplan.pool.get(sp[j]!);
    if (t) return t;
    const r = rowOf(j);
    return r ? leafParas(oi, lastRow.get(r)!) : null;
  };
  const badProps = wordProps(oi, op, si, sp, al, key, fk, rowFrom, cutO, ids);
  // Review 13, findings 1, 6 and 12: format, link and revision keys read character by character (docx-scope.ts).
  problems.push(...charScopeProblems(oi, op, si, sp, al.hunks, key, fk, ids), ...rejectProblems(oi, op, si, sp, al.hunks, ids.revs));
  // Review 9, finding 9: a paragraph mark's revision (w:ins, w:del, w:moveFrom, w:moveTo in
  // its w:pPr/w:rPr) may be lost, as lossless.md says, but stays on its own mark: of the
  // paragraphs a split makes from one original, only the last (which ends where it ended) may
  // carry it, and a new paragraph carries none.
  {
    const markRevs = (idx: XmlIndex, p: XmlElementSpan) => {
      const pPr = idx.children(p).find((c) => c.name === "w:pPr");
      const rPr = pPr ? idx.children(pPr).find((c) => c.name === "w:rPr") : undefined;
      return rPr ? idx.children(rPr).filter((c) => /^w:(ins|del|moveFrom|moveTo)$/.test(c.name)).map((c) => idx.text.slice(c.start, c.end)) : [];
    };
    for (const h of al.hunks) {
      const carrier = markCarriers(h.o.map((i) => wordText(oi, op[i]!)), h.s.map((j) => wordText(si, sp[j]!)));
      for (const [k, j] of h.s.entries()) {
        const allowed = new Set(h.o.filter((_, n) => carrier[n] === k).flatMap((i) => markRevs(oi, op[i]!)));
        const stray = markRevs(si, sp[j]!).filter((x) => !allowed.has(x) && !revDeclared(x));
        if (stray.length) problems.push(`a paragraph mark revision on another paragraph than its own: ${stray[0]!.slice(0, 60)}`);
      }
    }
  }
  for (const h of al.hunks) {
    // s1 (finding S1-3): a formatting-only paragraph is judged on its own text, not on its
    // declared neighbours' in the same hunk (text typed into, or an Enter in, the paragraph next
    // to it). Its continuation keeps its place in the hunk, moved at most by the number of
    // paragraphs the hunk gained or lost (d), and must have the same text.
    const fo = h.o.filter((i) => formatOnly.has(key(i)));
    const d = h.s.length - h.o.length;
    const changed = fo.filter((i) => {
      const a = h.o.indexOf(i);
      for (let k = Math.max(0, Math.min(a, a + d)); k <= Math.min(h.s.length - 1, Math.max(a, a + d)); k++) if (wordText(si, sp[h.s[k]!]!) === wordText(oi, op[i]!)) return false;
      return true;
    });
    if (changed.length) problems.push(`p:${key(changed[0]!)}: declared for formatting only (rpr:/ppr:), but its text changed`);
    // Review 6, finding 12 (B4): paragraphs joined into fewer lose their boundary and the
    // text deleted or typed there, nothing else: a line break or tab dropped away from the
    // join is a second deletion.
    if (h.s.length && h.s.length < h.o.length) {
      const A = h.o.map((i) => wordText(oi, op[i]!)).join("\u2029"), B = h.s.map((j) => wordText(si, sp[j]!)).join("\u2029");
      let pre = 0;
      while (pre < A.length && pre < B.length && A[pre] === B[pre]) pre++;
      let suf = 0;
      while (suf < A.length - pre && suf < B.length - pre && A[A.length - 1 - suf] === B[B.length - 1 - suf]) suf++;
      const del = A.slice(pre, A.length - suf), ins = B.slice(pre, B.length - suf);
      const at = ins ? del.indexOf(ins) : -1;
      if (at > 0 && at + ins.length < del.length && (/^[\n\t]+$/.test(del.slice(0, at)) || /^[\n\t]+$/.test(del.slice(at + ins.length)))) problems.push(`a join of ${h.o.length} paragraphs also dropped a line break or tab away from the join`);
    }
  }
  // Markers stay in order and next to their text (review 4, finding 4).
  // Blocks of top-level paragraphs (a text-box host counts as one, so a join
  // with a host keeps the markers on both sides in one block: review 5, docx-088).
  const tops = (idx: XmlIndex, root: XmlElementSpan) => {
    const ps = idx.elements.filter((e) => e.name === "w:p" && e.start >= root.start && e.end <= root.end);
    return ps.filter((p) => !ps.some((q) => q !== p && q.start < p.start && p.end < q.end));
  };
  const to = tops(oi, oe), ts = tops(si, se);
  // A top paragraph holding a declared one takes no partner (as in alignParagraphs): a byte-identical
  // undeclared paragraph elsewhere must not pair with it and split one join into two blocks (a19
  // sweep: pandoc headers.docx, "Some more plain text." twice around a joined heading).
  const declaredTop = (t: XmlElementSpan) => op.some((p, i) => allowed.has(key(i)) && p.start >= t.start && p.end <= t.end);
  for (const h of align(to.map((p, i) => (declaredTop(p) ? `\u0002${i}` : text(oi, p))), ts.map((p) => text(si, p))).hunks)
    for (const p of markerProblems(oi, h.o.map((i) => to[i]!), si, h.s.map((j) => ts[j]!), skip)) if (!problems.includes(p)) problems.push(p);
  if (badProps.length) problems.push(`${badProps.length} paragraphs whose w:pPr/w:rPr is not the one of the paragraph they replace (formatting needs rpr:/ppr: keys, which allow only w:b/w:i/w:u and w:numPr), e.g. ${badProps[0]!.slice(0, 80)}`);
  const dupIds = duplicateRevisionIds(oi, oe, si, se);
  if (dupIds.length) problems.push(`revision ids used twice: w:id ${dupIds.slice(0, 3).join(", ")}`);
  const mo = wordMarkers(oi, oe, skip), ms = wordMarkers(si, se, skip);
  if (JSON.stringify(mo) !== JSON.stringify(ms)) {
    const gone = mo.filter((x) => !ms.includes(x)), extra = ms.filter((x) => !mo.includes(x));
    problems.push(`comment/bookmark/revision/field/sdt markers changed: ${[...gone.map((x) => `-${x.trim()}`), ...extra.map((x) => `+${x.trim()}`)].slice(0, 4).join(" ") || `${mo.length} -> ${ms.length}`}`);
  }
  return problems;
}

export function checkInside(oi: XmlIndex, oe: XmlElementSpan, si: XmlIndex, se: XmlElementSpan, ed: InsideEdit): string[] {
  // p-xlsx: a drawing's anchors after a declared row or column op (xlsx-anchors.ts).
  if (/^(\w+:)?wsDr$/.test(ed.element) && (ed.changed ?? []).some((k) => k.startsWith("anchors:"))) return checkAnchors(oi, oe, si, se, ed.changed ?? []);
  // p-xlsx: a chart's formulas after a declared row or column op on the sheet they read (xlsx-chart-refs.ts).
  if ((ed.changed ?? []).some((k) => k.startsWith("chartrefs:"))) return checkChartRefs(oi, oe, si, se, ed.changed ?? []);
  // p-xlsx: a table's ranges after a declared row or column op on its sheet (xlsx-tables.ts).
  if (/^(\w+:)?table$/.test(ed.element) && (ed.changed ?? []).some((k) => k.startsWith("tables:"))) return checkTables(oi, oe, si, se, ed.changed ?? []);
  if (/^(\w+:)?singleXmlCells$/.test(ed.element) && (ed.changed ?? []).some((k) => k.startsWith("xmlcells:"))) return checkXmlCells(oi, oe, si, se, ed.changed ?? []);
  if (/^w:(body|tc|tbl|tr|p|sdtContent|txbxContent|ftr|hdr|footnote|endnote|comment)$/.test(ed.element) && oi.elements.some((e) => e.name === "w:p")) return checkWordParagraphs(oi, oe, si, se, ed);
  // Review 5, finding 8: sheet ids and names (case-insensitive) stay unique, wherever the sheets are declared.
  const sheetDup = (idx: XmlIndex, root: XmlElementSpan) => {
    const sh = idx.elements.filter((e) => e.name.replace(/^\w+:/, "") === "sheet" && idx.elements[e.parent]?.name.replace(/^\w+:/, "") === "sheets" && e.start >= root.start && e.end <= root.end);
    const dups = (vals: string[]) => vals.filter((v, i) => vals.indexOf(v) !== i);
    return new Set([...dups(sh.map((e) => `sheetId ${e.attributes.sheetId}`)), ...dups(sh.map((e) => `name ${(e.attributes.name ?? "").toUpperCase()}`))]);
  };
  if (/^(\w+:)?(sheets|workbook)$/.test(ed.element)) {
    const was = sheetDup(oi, oe);
    const now = [...sheetDup(si, se)].filter((x) => !was.has(x));
    if (now.length) return [`two sheets share a ${now.join(", ")}`];
  }
  if (ed.append) {
    const o = oe.selfClosing ? "" : oi.text.slice(oe.contentStart, oe.contentEnd);
    const s = se.selfClosing ? "" : si.text.slice(se.contentStart, se.contentEnd);
    return s.startsWith(o) ? [] : [`append-only <${ed.element}>: original content not kept as a prefix`];
  }
  if (ed.element === "p:txBody") return checkTextBody(oi, oe, si, se, ed.changed ?? []);
  const allowed = new Set(ed.changed ?? []);
  // An item is allowed when its key, or the key of an item around it, is declared.
  const parents = new Map<string, string>();
  // Declared shallow containers do not pass their permission on to their children.
  const deep = (k: string | undefined, first = true): boolean => !!k && ((allowed.has(k) && (first || !isShallow(k))) || deep(parents.get(k), false));
  const isAllowed = (k: string, owner: string | undefined) => {
    if (owner) parents.set(k, owner);
    return deep(k);
  };
  const a = collect(oi, oe, isAllowed), b = collect(si, se, isAllowed);
  // No keyed children on either side: a keyed element (a cell, a relationship)
  // or one with text only is itself the change; any other element has no key
  // definition for what is inside it, so nothing could be checked: refuse it.
  if (a.shells.size === 0 && b.shells.size === 0) {
    const unit = keyOf(oi, oe) !== null || (oi.children(oe).length === 0 && si.children(se).length === 0);
    return unit || oi.text.slice(oe.start, oe.end) === si.text.slice(se.start, se.end) ? [] : [`<${ed.element}> has no keys for its children: declare a keyed element or one with keyed children`];
  }
  const problems: string[] = [];
  if (/^(\w+:)?(worksheet|sheetData|row)$/.test(ed.element)) problems.push(...checkSheet(oi, oe, si, se, ed.changed ?? []));
  // Review 5, finding 13: only duplicates the original does not have.
  // Review 6, finding 16: a duplicate the original has may change its key with a row or
  // column move (calcChain cell:B1 twice -> cell:B3 twice), so only more duplicates count.
  const newDup = b.dup.length > a.dup.length ? b.dup.filter((k) => !a.dup.includes(k)) : [];
  if (newDup.length) problems.push(`duplicate keys ${newDup.slice(0, 3).join(" ")}`);
  // Review 5, finding 1: a declared element whose own key is declared (row{rowTag:7,...})
  // may change its start tag, as that key allows anywhere else.
  const own = keyOf(oi, oe);
  const rootOf = (x: string) => (own && allowed.has(own) ? x.replace(/^<[^>]*>/, "") : x);
  if (rootOf(a.root) !== rootOf(b.root)) problems.push(`<${ed.element}> changed outside its keyed children`);
  const keys = new Set([...a.shells.keys(), ...b.shells.keys()]);
  const undeclared: string[] = [];
  for (const k of keys) {
    const x = a.shells.get(k), y = b.shells.get(k);
    if (x === y) continue;
    if (!deep(k)) {
      undeclared.push(x === undefined ? `+${k}` : y === undefined ? `-${k}` : k);
      continue;
    }
    if (k.endsWith("txBody") && allowed.has(k) && x !== undefined && y !== undefined) {
      // Paragraph keys of this body: "shape:4/p:0" next to "shape:4/txBody", or "p:0" next to an unscoped "txBody".
      const scope = k.slice(0, -"txBody".length);
      const pk = [...allowed].filter((x) => x.startsWith(`${scope}p:`) || x === `${scope}fmt` || x.startsWith(`${scope}fmt@`)).map((x) => x.slice(scope.length));
      for (const p of checkTextBody(oi, a.els.get(k)!, si, b.els.get(k)!, pk)) problems.push(`txBody: ${p}`);
      // A PPTX table cell that another cell's span covers (hMerge, vMerge) is not drawn: its text must not change.
      const cell = a.els.get(a.parent.get(k) ?? "");
      if (cell?.name === "a:tc" && [cell.attributes.hMerge, cell.attributes.vMerge].some((v) => v === "1" || v === "true")) problems.push(`${a.parent.get(k)}: text changed in a cell hidden by a merge`);
    }
  }
  if (undeclared.length) problems.push(`${undeclared.length} undeclared children changed: ${undeclared.slice(0, 6).join(" ")}`);
  // Review 3, findings 8 and 9: a declared shallow key (rowTag:, cols, fonts, ...)
  // lets only its own start tag change. What else is in it (unkeyed children
  // such as a <c> with no r, the place of undeclared children) stays, and the
  // keyed children both sides have keep their order.
  const tagless = (x: string) => insignificant(x.replace(/^<[^>]*>/, ""));
  for (const k of keys) {
    const x = a.shells.get(k), y = b.shells.get(k);
    if (x === undefined || y === undefined || !allowed.has(k) || !isShallow(k)) continue;
    if (tagless(x) !== tagless(y)) problems.push(`${k}: changed beyond its start tag (shallow key)`);
    const ka = a.kids.get(k) ?? [], kb = b.kids.get(k) ?? [];
    const common = ka.filter((c) => kb.includes(c));
    // p-xlsx (POI xssf-enum): after a declared column or row op each dv:<sqref> key names the rule now at that range,
    // often another one, so the keys both sides have say nothing about order; sheet-rules checks each moved rule.
    // r13: the same for merge:<ref> keys under a shallow mergeCells (the shift is checked by sheet-rules and references.ts).
    const shifted = (k === "dataValidations" || k === "mergeCells") && (ed.changed ?? []).some((x) => x.startsWith("shift:"));
    if (!shifted && JSON.stringify(common) !== JSON.stringify(kb.filter((c) => ka.includes(c)))) problems.push(`${k}: its children changed order`);
  }
  // c6.md R9: a declared existing list definition may only move (w:ind left/start
  // in its levels); a declared w:num must be a new one.
  const indentless = (x: string) => x.replace(/<w:ind\b[^>]*>/g, (t) => t.replace(/\s+w:(left|start)="[^"]*"/g, ""));
  for (const k of keys) {
    const x = a.shells.get(k), y = b.shells.get(k);
    if (x === undefined || x === y || !allowed.has(k)) continue;
    // Review 3, finding 5: a declared existing definition is never deleted.
    if (y === undefined && (k.startsWith("abstractNum:") || k.startsWith("num:"))) problems.push(`${k}: an existing list definition was deleted`);
    if (y === undefined) continue;
    if (k.startsWith("abstractNum:") && indentless(x) !== indentless(y)) problems.push(`${k}: changed more than its level indents`);
    if (k.startsWith("num:")) problems.push(`${k}: an existing w:num changed`);
  }
  return problems;
}
