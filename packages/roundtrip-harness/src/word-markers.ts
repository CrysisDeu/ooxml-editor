/**
 * DOCX markers by position (review 4, findings 4, 8 and 10). For a block of
 * changed paragraphs, the markers inside them (comment and bookmark ranges,
 * note and comment references, field characters and instructions, simple
 * fields, hyperlinks, inline content controls with their w:sdtPr, revision
 * containers, drawings and objects) must come in the same order with the same
 * attributes, and each must sit where its text went: its offset in the block's
 * text, carried through a character diff of the block's text, must land in
 * the place the diff gives (either side of text typed right at it).
 */
import { diffChars } from "diff";
import type { XmlElementSpan, XmlIndex } from "@ooxml-editor/opc-patch";

const POINTS = new Set([
  "w:commentRangeStart", "w:commentRangeEnd", "w:commentReference", "w:bookmarkStart", "w:bookmarkEnd",
  "w:footnoteReference", "w:endnoteReference", "w:fldChar", "w:instrText",
  "w:moveFromRangeStart", "w:moveFromRangeEnd", "w:moveToRangeStart", "w:moveToRangeEnd",
  "w:drawing", "w:pict", "w:object", "mc:AlternateContent",
]);
const CONTAINERS = new Set(["w:hyperlink", "w:fldSimple", "w:sdt", "w:ins", "w:del", "w:moveFrom", "w:moveTo", "w:smartTag", "w:customXml"]);
/** Whole text is part of the marker's identity. */
const WHOLE = new Set(["w:instrText", "w:drawing", "w:pict", "w:object", "mc:AlternateContent"]);

interface Mark {
  sig: string;
  at: number;
  /** A PPTX field's text length. */
  len?: number;
}

function stream(idx: XmlIndex, paras: XmlElementSpan[], skip: (idx: XmlIndex, e: XmlElementSpan) => boolean = () => false): { text: string; marks: Mark[] } {
  let text = "";
  const marks: Mark[] = [];
  const attrs = (e: XmlElementSpan) => Object.entries(e.attributes).sort().map(([k, v]) => `${k}=${v}`).join(" ");
  const walk = (e: XmlElementSpan) => {
    const n = e.name;
    if (n === "w:rPr" || n === "w:pPr") return;
    // f3: a marker a declared id key covers is no marker (its content, deleted text included, still counts).
    const declared = skip(idx, e);
    if (POINTS.has(n)) {
      if (declared) return;
      marks.push({ sig: WHOLE.has(n) ? idx.text.slice(e.start, e.end) : `${n} ${attrs(e)}`, at: text.length });
      return;
    }
    if (n === "w:t" || n === "w:delText") {
      text += idx.text.slice(e.contentStart, e.contentEnd);
      return;
    }
    if (n === "w:tab") return void (text += "\t");
    if (n === "w:sym") return void (text += "\ufffc"); // a symbol is one character (review 5, finding 14)
    if (n === "w:br" || n === "w:cr") return void (text += "\n");
    let close: string | null = null;
    if (CONTAINERS.has(n) && !declared) {
      const prs = n === "w:sdt" ? idx.children(e).filter((c) => c.name === "w:sdtPr" || c.name === "w:sdtEndPr") : [];
      const sig = `${n} ${attrs(e)}${prs.map((pr) => " " + idx.text.slice(pr.start, pr.end)).join("")}`;
      marks.push({ sig: `<${sig}`, at: text.length });
      close = `>${sig}`;
    }
    for (const c of idx.children(e)) if (!(n === "w:sdt" && (c.name === "w:sdtPr" || c.name === "w:sdtEndPr"))) walk(c);
    if (close) marks.push({ sig: close, at: text.length });
  };
  paras.forEach((p, i) => {
    if (i) text += "\u2029";
    walk(p);
  });
  // Review 9, finding 11: a field with no result (no separate: XE, TC, RD) draws nothing, so
  // text typed at it may land before or after it; its begin, code and end carry no side ("~").
  const stack: number[][] = [];
  marks.forEach((m, k) => {
    if (/^w:fldChar .*w:fldCharType=begin/.test(m.sig)) stack.push([k]);
    else if (stack.length && (m.sig.startsWith("<w:instrText") || /^w:fldChar .*w:fldCharType=separate/.test(m.sig))) stack[stack.length - 1]!.push(k);
    else if (stack.length && /^w:fldChar .*w:fldCharType=end/.test(m.sig)) {
      const f = [...stack.pop()!, k];
      // ... and so is one whose result is empty (review 11, finding 12: a FORMDROPDOWN shows its
      // entry, not text, so text typed at the end of its paragraph goes after it, as in Word).
      const sep = f.find((x) => /fldCharType=separate/.test(marks[x]!.sig));
      if (sep === undefined || marks[sep]!.at === m.at) for (const x of f) marks[x] = { ...marks[x]!, sig: "~" + marks[x]!.sig };
    }
  });
  return { text, marks };
}

export function markerProblems(oi: XmlIndex, op: XmlElementSpan[], si: XmlIndex, sp: XmlElementSpan[], skip?: (idx: XmlIndex, e: XmlElementSpan) => boolean): string[] {
  return compareStreams(stream(oi, op, skip), joinSplitLinks(stream(si, sp, skip)), wordSide);
}

/**
 * Enter inside a hyperlink splits it into one w:hyperlink per paragraph, as Word does
 * (review 6, finding 9): a link that closes at a paragraph end and reopens, with the
 * same attributes, at the next paragraph's start is read as one link.
 */
function joinSplitLinks(s: { text: string; marks: Mark[] }): { text: string; marks: Mark[] } {
  const out: Mark[] = [];
  for (let i = 0; i < s.marks.length; i++) {
    const m = s.marks[i]!, n = s.marks[i + 1];
    if (m.sig.startsWith(">w:hyperlink ") && n && n.sig === "<" + m.sig.slice(1) && n.at === m.at + 1 && s.text[m.at] === "\u2029") {
      i++;
      continue;
    }
    out.push(m);
  }
  return { text: s.text, marks: out };
}

/** Text typed right at a field must stay outside it: a field's begin, code and separator sit after such text, its end before it (review 5, finding 2). */
function wordSide(sig: string): "after" | "before" | null {
  if (/^w:fldChar .*w:fldCharType=(begin|separate)/.test(sig) || sig.startsWith("<w:instrText") || sig.startsWith("<w:fldSimple")) return "after";
  if (/^w:fldChar .*w:fldCharType=end/.test(sig) || sig.startsWith(">w:fldSimple")) return "before";
  return null;
}

/** PPTX: fields, line breaks and hyperlinks of a text body's paragraphs, by position (review 5, finding 5). */
export function pptxMarkerProblems(oi: XmlIndex, op: XmlElementSpan[], si: XmlIndex, sp: XmlElementSpan[]): string[] {
  const stream = (idx: XmlIndex, ps: XmlElementSpan[]) => {
    let text = "";
    const marks: Mark[] = [];
    const attrs = (e: XmlElementSpan) => Object.entries(e.attributes).sort().map(([k, v]) => `${k}=${v}`).join(" ");
    let open = "";
    // A link still open at a paragraph's end goes on into the next paragraph when its first
    // run has the same link (Enter inside a link: review 7, finding 9); else it ends there.
    let endAt = -1;
    const close = () => {
      if (open) marks.push({ sig: `>${open}`, at: endAt >= 0 ? endAt : text.length });
      open = "";
      endAt = -1;
    };
    ps.forEach((p, i) => {
      if (i) text += "\u2029";
      for (const c of idx.children(p)) {
        if (c.name === "a:pPr" || c.name === "a:endParaRPr") continue;
        if (endAt >= 0 && c.name !== "a:r") close();
        // A field holds its text, so deleting it is deleting text; flattening it into a run
        // keeps that text and so does not count as deleting the field (review 4, T2).
        if (c.name === "a:fld") {
          const ft = idx.children(c).filter((k) => k.name === "a:t").map((k) => idx.text.slice(k.contentStart, k.contentEnd)).join("") || "\ufffc";
          marks.push({ sig: `a:fld ${attrs(c)}`, at: text.length, len: ft.length });
          text += ft;
        }
        else if (c.name === "a:br") marks.push({ sig: "a:br", at: text.length });
        else if (c.name === "a:r") {
          const rpr = idx.children(c).find((k) => k.name === "a:rPr");
          const links = (rpr ? idx.children(rpr).filter((k) => k.name === "a:hlinkClick" || k.name === "a:hlinkMouseOver").map((k) => `${k.name} ${attrs(k)}`) : []).join(" ");
          // Neighbouring runs with the same link are one link (a split run stays one link).
          if (links !== open) {
            close();
            if (links) marks.push({ sig: `<${links}`, at: text.length });
            open = links;
          }
          endAt = -1;
          for (const t of idx.children(c).filter((k) => k.name === "a:t")) text += idx.text.slice(t.contentStart, t.contentEnd);
          continue;
        }
        close();
      }
      if (open) endAt = text.length;
    });
    close();
    return { text, marks };
  };
  const a = stream(oi, op), b = stream(si, sp);
  // Delete next to a line break, or Shift+Enter, removes or adds an a:br: a text edit.
  // When only the number of a:br differs, the other markers are checked without them.
  // shortcut: then the kept a:br are not pinned to their text; a line break moved while
  // another is deleted passes. With the same number, a moved a:br FAILs (review 5, P4).
  const brs = (m: Mark[]) => m.filter((x) => x.sig === "a:br").length;
  const rest = (m: Mark[]) => m.filter((x) => x.sig !== "a:br");
  const a1 = brs(a.marks) !== brs(b.marks) ? { text: a.text, marks: rest(a.marks) } : a;
  const b1 = brs(a.marks) !== brs(b.marks) ? { text: b.text, marks: rest(b.marks) } : b;
  return compareStreams(dropDeleted(a1, b1), b1, () => null);
}

/**
 * Review 6, finding 5: a field or a hyperlink whose whole text was deleted (selected
 * with the text around it, then deleted or retyped) may go with it. Marks of `a` that
 * `b` lacks, and that cover only deleted characters, are dropped before comparing.
 */
function dropDeleted(a: { text: string; marks: Mark[] }, b: { text: string; marks: Mark[] }): { text: string; marks: Mark[] } {
  const removed: boolean[] = [];
  for (const c of diffChars(a.text, b.text)) if (!c.added) for (let k = 0; k < c.value.length; k++) removed.push(!!c.removed);
  // Gone with its text: nothing of the span is kept, or (a retype that the character diff pairs
  // with stray letters) no three characters of it are kept in a row.
  const gone = (s: number, e: number) => {
    if (e <= s) return false;
    let run = 0;
    for (let k = s; k < e; k++) if ((run = removed[k] ? 0 : run + 1) >= 3) return false;
    return removed.slice(s, e).some(Boolean);
  };
  const span = (i: number): [number, number] | null => {
    const m = a.marks[i]!;
    if (m.sig.startsWith("a:fld")) return [m.at, m.at + (m.len ?? 1)];
    const name = m.sig.slice(1);
    if (m.sig.startsWith("<")) {
      const j = a.marks.findIndex((x, k) => k > i && x.sig === `>${name}`);
      return j < 0 ? null : [m.at, a.marks[j]!.at];
    }
    if (m.sig.startsWith(">")) {
      let j = -1;
      for (let k = i - 1; k >= 0 && j < 0; k--) if (a.marks[k]!.sig === `<${name}`) j = k;
      return j < 0 ? null : [a.marks[j]!.at, m.at];
    }
    return null;
  };
  const kept: Mark[] = [];
  let j = 0;
  a.marks.forEach((m, i) => {
    if (b.marks[j]?.sig === m.sig) return void (kept.push(m), j++);
    const sp = span(i);
    if (sp && gone(sp[0], sp[1])) return; // deleted with its text
    kept.push(m);
  });
  return { text: a.text, marks: kept };
}

function compareStreams(a: { text: string; marks: Mark[] }, b: { text: string; marks: Mark[] }, side: (sig: string) => "after" | "before" | null): string[] {
  if (!a.marks.length && !b.marks.length) return [];
  const sa = a.marks.map((m) => m.sig), sb = b.marks.map((m) => m.sig);
  if (JSON.stringify(sa) !== JSON.stringify(sb)) {
    const gone = sa.filter((x) => !sb.includes(x)), extra = sb.filter((x) => !sa.includes(x));
    const what = [...gone.map((x) => `-${x.slice(0, 60)}`), ...extra.map((x) => `+${x.slice(0, 60)}`)].slice(0, 3).join(" ");
    return [`markers changed or reordered: ${what || `${sa.length} markers, order changed`}`];
  }
  // Where each original offset can be in the saved text: [lo, hi].
  const lo: number[] = [], hi: number[] = [];
  let o = 0, s = 0;
  lo[0] = hi[0] = 0;
  const inserts: { o: number; s: number; v: string }[] = [];
  const chunks = diffChars(a.text, b.text);
  for (const c of chunks) {
    const n = c.value.length;
    if (c.added) {
      hi[o] = s + n;
      inserts.push({ o, s, v: c.value });
      s += n;
    } else if (c.removed) {
      for (let k = 1; k <= n; k++) lo[o + k] = hi[o + k] = s;
      o += n;
    } else {
      for (let k = 1; k <= n; k++) lo[o + k] = hi[o + k] = s + k;
      o += n;
      s += n;
    }
  }
  // a23 (s1 finding S1-4): an insertion next to the same text could sit a few characters
  // earlier or later (Enter beside an empty paragraph adds a paragraph end next to another);
  // the diff picks one place. Each original offset it can slide over may be on either side of it.
  for (const { o: io, s: is, v } of inserts) {
    const n = v.length;
    let l = 0;
    while (io - 1 - l >= 0 && a.text[io - 1 - l] === v[(((n - 1 - l) % n) + n) % n] && b.text[is - 1 - l] === a.text[io - 1 - l]) l++;
    for (let k = 1; k <= l; k++) hi[io - k] = Math.max(hi[io - k]!, is - k + n);
    let r = 0;
    while (io + r < a.text.length && a.text[io + r] === v[r % n] && b.text[is + n + r] === a.text[io + r]) r++;
    for (let k = 1; k <= r; k++) lo[io + k] = Math.min(lo[io + k]!, is + k);
  }
  // Changed stretches: runs of inserted and deleted text, joined across equal text
  // shorter than GAP (a character diff pairs deleted text with stray kept letters).
  // A marker inside a deleted stretch may land anywhere in what replaced it
  // (review 5, finding 3).
  const GAP = 8;
  const groups: { o0: number; o1: number; s0: number; s1: number }[] = [];
  {
    let o = 0, s = 0;
    let cur: { o0: number; o1: number; s0: number; s1: number } | null = null;
    let pend: { o: number; s: number } | null = null; // a short equal run that may join two changes
    for (const c of diffChars(a.text, b.text)) {
      const n = c.value.length;
      if (!c.added && !c.removed) {
        if (cur && n < GAP) pend = { o: n, s: n };
        else if (cur) (groups.push(cur), (cur = null), (pend = null));
        o += n;
        s += n;
        continue;
      }
      if (cur && pend) pend = null;
      else if (!cur) cur = { o0: o, o1: o, s0: s, s1: s };
      if (c.removed) o += n;
      else s += n;
      cur.o1 = o;
      cur.s1 = s;
    }
    if (cur) groups.push(cur);
    // A stretch can slide over repeated text ("a| 100" or "a |100"): widen it to every place it could be.
    for (const g of groups) {
      const same = (i: number, j: number) => a.text[i] === a.text[j];
      let l = 0;
      // A stretch that is mostly deletion slides by the original text alone (its few
      // "kept" letters are the diff's pairing, not the editor's); others by both texts.
      const del = g.o1 - g.o0 > g.s1 - g.s0;
      const sameB = (i: number, j: number) => del || g.s0 === g.s1 || b.text[i] === b.text[j];
      while (g.o0 - l > 0 && g.s0 - l > 0 && same(g.o0 - 1 - l, g.o1 - 1 - l) && sameB(g.s0 - 1 - l, g.s1 - 1 - l)) l++;
      let r = 0;
      while (g.o1 + r < a.text.length && g.s1 + r < b.text.length && same(g.o0 + r, g.o1 + r) && sameB(g.s0 + r, g.s1 + r)) r++;
      g.o0 -= l;
      g.s0 -= l;
      g.o1 += r;
      g.s1 += r;
    }
  }
  // Review 8, finding 11: when the saved text is the original with one stretch cut out (a
  // cross-paragraph Delete), a marker that was inside the stretch may stay at the cut (a note
  // reference kept). Where the cut is can slide over repeated text: [c0, c1] in the saved text.
  let p = 0, q = 0;
  while (p < b.text.length && a.text[p] === b.text[p]) p++;
  while (q < b.text.length - 0 && q < a.text.length && a.text[a.text.length - 1 - q] === b.text[b.text.length - 1 - q]) q++;
  const cut = p + q >= b.text.length && a.text.length > b.text.length ? { c0: b.text.length - Math.min(q, b.text.length), c1: Math.min(p, b.text.length), len: a.text.length - b.text.length } : null;
  // ... and when one stretch was replaced by much shorter text (a selection across paragraphs
  // retyped), a marker inside the stretch may land anywhere in the new text: the character diff
  // can pair the new text with letters inside the stretch and split it (a19 sweep: PowerTools
  // Source1.docx, a link deleted with "…memory s|…Wordpro" and "joined" typed over it).
  // shortcut: "much shorter" is half or less; a retype of similar length goes by the diff's groups.
  const pre = Math.min(p, a.text.length, b.text.length);
  let suf = 0;
  while (suf < Math.min(a.text.length, b.text.length) - pre && a.text[a.text.length - 1 - suf] === b.text[b.text.length - 1 - suf]) suf++;
  const rep = { o0: pre, o1: a.text.length - suf, s0: pre, s1: b.text.length - suf };
  const replaced = rep.o1 - rep.o0 >= 2 * (rep.s1 - rep.s0) && rep.o1 > rep.o0;
  const moved = a.marks
    .map((m, i) => [m, b.marks[i]!] as const)
    .filter(([m, x]) => {
      const d = side(m.sig);
      if (cut && !d && m.at > cut.c0 && m.at < cut.c1 + cut.len && x.at >= cut.c0 && x.at <= cut.c1) return false;
      if (replaced && !d && m.at > rep.o0 && m.at < rep.o1 && x.at >= rep.s0 && x.at <= rep.s1) return false;
      const okDiff = d === "after" ? x.at === hi[m.at] : d === "before" ? x.at === lo[m.at] : x.at >= lo[m.at]! && x.at <= hi[m.at]!;
      if (okDiff) return false;
      // shortcut: a deletion's ends are known to a couple of characters only (the diff may
      // pair a deleted space or digit with a kept one); a smarter word-level alignment would tighten this.
      const slack = (g: (typeof groups)[number]) => (!d && g.o1 - g.o0 > g.s1 - g.s0 ? 2 : 0);
      return !groups.some((g) => (d ? m.at > g.o0 && m.at < g.o1 : m.at >= g.o0 && m.at <= g.o1) && x.at >= g.s0 - slack(g) && x.at <= g.s1 + slack(g));
    });
  return moved.length ? [`${moved.length} markers moved away from their text${moved.some(([m]) => side(m.sig)) ? " (or text typed into a field)" : ""}, e.g. ${moved[0]![0].sig.slice(0, 60)}`] : [];
}
