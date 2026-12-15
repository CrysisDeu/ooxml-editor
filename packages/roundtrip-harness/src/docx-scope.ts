/**
 * Review 13, findings 1, 6 and 12: what a DOCX format, link or tracked-change key covers, read
 * character by character instead of paragraph by paragraph.
 *
 * - Format scope: a key with a range (`rpr:p:<n>@<a>-<b>`, `rp:<prop>:p:<n>@<a>-<b>`: the editor's
 *   selection, characters a..b of paragraph n) frees its properties on those characters only; a key
 *   without one, on the whole paragraph (as before). A `link:<r:id>` key frees the link look (w:rStyle,
 *   w:color, w:u) on the characters inside that hyperlink, on either side. Every other kept character
 *   (paired by a diff of the paragraphs' characters) keeps its run's properties. Checked on the
 *   paragraphs that carry such a key; the paragraph rules (inside.ts wordProps) still run as before.
 * - Size values: where a declared size changed a character's w:sz, its w:szCs is the same value (the
 *   editor writes both).
 * - Tracked changes: in a paragraph that holds a declared revision, rejecting every revision gives the
 *   text that rejecting every revision of the original gives: a w:ins holds only text the save added,
 *   and a w:del's w:delText is the text it deleted.
 */
import type { XmlElementSpan, XmlIndex } from "@ooxml-editor/opc-patch";
import { align } from "./align.js";
import { dropDeclaredRevs, rejectedProps, stripRPr, type FormatKeys, type IdKeys } from "./docx-features.js";

interface Ch { ch: string; rPr: string; link: string | null; para: number; at: number }

/** XML character references and the five entities, decoded. */
export const unescapeXml = (t: string) =>
  t.replace(/&(lt|gt|amp|quot|apos|#x[0-9a-f]+|#\d+);/gi, (_m, e: string) => (e[0] === "#" ? String.fromCodePoint(e[1] === "x" || e[1] === "X" ? parseInt(e.slice(2), 16) : Number(e.slice(1))) : ({ lt: "<", gt: ">", amp: "&", quot: '"', apos: "'" } as Record<string, string>)[e.toLowerCase()]!));
const relIdOf = (a: Record<string, string>) => Object.entries(a).find(([x]) => /^[\w.-]+:id$/.test(x) && !x.startsWith("xmlns") && x !== "w:id")?.[1] ?? null;

/**
 * The paragraph's characters as the editor counts its offsets (docx-editor para.ts parsePara): the w:t text
 * and the atoms (a tab, a non-breaking hyphen, a symbol) of its runs, in UTF-16 units, through the wrappers
 * (a hyperlink, a content control, an insertion, a simple field, a ruby's base); not deleted text, a field's
 * code, hidden (w:vanish) runs or a line break. Each with its run's w:rPr and its hyperlink.
 */
const WRAPPERS = new Set(["w:hyperlink", "w:sdt", "w:sdtContent", "w:smartTag", "w:customXml", "w:ins", "w:moveTo", "w:fldSimple", "w:dir", "w:bdo"]);
const ATOMS: Record<string, string> = { "w:tab": "\t", "w:ptab": "\t", "w:noBreakHyphen": "\u2011", "w:sym": "\ufffc" };
export function wordChars(idx: XmlIndex, p: XmlElementSpan, para: number): Ch[] {
  const out: Ch[] = [];
  const fields: string[] = [];
  const visit = (el: XmlElementSpan, link: string | null) => {
    for (const c of idx.children(el)) {
      if (c.name === "w:r") run(c, link);
      else if (c.name === "w:ruby") {
        const base = idx.children(c).find((x) => x.name === "w:rubyBase");
        if (base) visit(base, link);
      } else if (WRAPPERS.has(c.name)) visit(c, c.name === "w:hyperlink" ? (relIdOf(c.attributes) ?? c.attributes["w:anchor"] ?? "") : link);
    }
  };
  const run = (r: XmlElementSpan, link: string | null) => {
    const kids = idx.children(r);
    const rp = kids.find((k) => k.name === "w:rPr");
    const rPr = rp ? idx.text.slice(rp.start, rp.end) : "";
    const vanish = rp ? idx.children(rp).some((k) => k.name === "w:vanish" && !/^(0|false|off)$/.test(k.attributes["w:val"] ?? "")) : false;
    for (const t of kids) {
      if (t.name === "w:fldChar") {
        const ty = t.attributes["w:fldCharType"];
        if (ty === "begin") fields.push("code");
        else if (ty === "separate" && fields.length) fields[fields.length - 1] = "result";
        else if (ty === "end") fields.pop();
        continue;
      }
      if (fields.includes("code") || vanish) continue;
      if (t.name === "w:ruby") {
        const base = idx.children(t).find((x) => x.name === "w:rubyBase");
        if (base) visit(base, link);
        continue;
      }
      const s = t.name === "w:t" && !t.selfClosing ? unescapeXml(idx.text.slice(t.contentStart, t.contentEnd)) : (ATOMS[t.name] ?? "");
      for (let i = 0; i < s.length; i++) out.push({ ch: s[i]!, rPr, link, para, at: out.length });
    }
  };
  visit(p, null);
  return out;
}

const markless = (x: string) => x.replace(/<w:(ins|del|moveFrom|moveTo)\b[^>]*\/>/g, "").replace(/(<w:rPrChange\b[^>]*?)\s+w:id="[^"]*"/, "$1");
const bare = (x: string) => (/^<w:rPr\s*(\/>|>\s*<\/w:rPr>)$/.test(x) ? "" : x);
const val = (x: string, tag: string) => new RegExp(`<w:${tag}\\s+w:val="([^"]*)"`).exec(x)?.[1];

export function charScopeProblems(oi: XmlIndex, op: XmlElementSpan[], si: XmlIndex, sp: XmlElementSpan[], hunks: { o: number[]; s: number[] }[], key: (i: number) => number, fk: FormatKeys, ids: IdKeys): string[] {
  const out: string[] = [];
  const scoped = (n: number) => fk.r.has(n);
  for (const h of hunks) {
    const A = h.o.flatMap((i) => wordChars(oi, op[i]!, i)), B = h.s.flatMap((j) => wordChars(si, sp[j]!, j));
    if (!h.o.some((i) => scoped(key(i))) && !(ids.links.size && [...A, ...B].some((c) => c.link !== null && ids.links.has(c.link)))) continue;
    const { pairs } = align(A.map((c) => c.ch), B.map((c) => c.ch));
    let bad = 0, sz = 0, example = "";
    // Review 15, finding 1: a character a join moved into the paragraph before is under that paragraph's
    // declaration now. A saved paragraph continues the original one its first kept character comes from (as the
    // editor's paragraph keeps the first half's origin), and its selections are in the saved paragraph's positions.
    const origin = new Map<number, number>();
    for (const [x, y] of pairs) if (!origin.has(B[y]!.para)) origin.set(B[y]!.para, A[x]!.para);
    // r17 (the input-path property test): of the saved paragraphs Enter made from one original, the first continues
    // it (its selections are in that one's positions); the others are new, under the rpr:+<k> keys.
    const first = new Map<number, number>();
    for (const [sp, op] of origin) if (!first.has(op) || sp < first.get(op)!) first.set(op, sp);
    for (const [x, y] of pairs) {
      const o = A[x]!, s = B[y]!, n = key(o.para);
      const m = key(origin.get(s.para) ?? o.para);
      const free = new Set<string>([...(fk.whole.get(n) ?? []), ...(fk.whole.get(m) ?? [])]);
      // Review 14, finding 3: a selection is in the saved paragraph's positions (the editor moves it with later typing).
      if (first.get(origin.get(s.para) ?? o.para) === s.para) {
        for (const r of fk.ranges.get(m) ?? []) if (r.a <= s.at && s.at < r.b) free.add(r.free);
      } else for (const k of fk.plusR) for (const f of k.free) free.add(f);
      if ((o.link !== null && ids.links.has(o.link)) || (s.link !== null && ids.links.has(s.link))) free.add("link");
      const norm = (z: string) => bare(stripRPr(markless(dropDeclaredRevs(z, ids.revs)), free));
      const ok = norm(o.rPr) === norm(s.rPr) || rejectedProps(o.rPr, ids.revs).some((z) => norm(z) === norm(s.rPr));
      if (!ok) (bad++, (example ||= `"${o.ch}" ${s.rPr.slice(0, 70)}`));
      if (free.has("sz") && val(o.rPr, "sz") !== val(s.rPr, "sz") && val(s.rPr, "szCs") !== undefined && val(s.rPr, "szCs") !== val(s.rPr, "sz")) sz++;
    }
    if (bad) out.push(`${bad} characters outside the declared format, link or selection have other run properties, e.g. ${example}`);
    if (sz) out.push(`${sz} characters whose declared size has a w:szCs of another value`);
  }
  return out;
}

/** The text a paragraph shows with every revision rejected: w:ins / w:moveTo content left out, w:delText / w:moveFrom kept. */
function rejectText(idx: XmlIndex, p: XmlElementSpan): string {
  let s = "";
  const inside = (e: XmlElementSpan, name: RegExp) => {
    for (let x = idx.elements[e.parent]; x && x.start >= p.start; x = idx.elements[x.parent]) if (name.test(x.name)) return true;
    return false;
  };
  for (let k = p.index + 1; k < idx.elements.length && idx.elements[k]!.start < p.end; k++) {
    const e = idx.elements[k]!;
    if (e.name === "w:p") break;
    if (e.name !== "w:t" && e.name !== "w:delText") continue;
    if (inside(e, /^w:(ins|moveTo)$/)) continue;
    s += unescapeXml(idx.text.slice(e.contentStart, e.contentEnd));
  }
  return s;
}
/** A paragraph mark the save inserted (Enter with tracking on): rejecting it joins the paragraph to the next. */
const markInserted = (idx: XmlIndex, p: XmlElementSpan) => {
  const pPr = idx.children(p).find((c) => c.name === "w:pPr");
  const rPr = pPr ? idx.children(pPr).find((c) => c.name === "w:rPr") : undefined;
  return !!rPr && idx.children(rPr).some((c) => c.name === "w:ins");
};
const holdsRev = (idx: XmlIndex, p: XmlElementSpan, revs: ReadonlySet<string>) => idx.elements.some((e) => e.start > p.start && e.end < p.end && /^w:(ins|del)$/.test(e.name) && revs.has(e.attributes["w:id"] ?? "\u0000"));

/**
 * shortcut: judged per hunk of changed paragraphs, so text typed with tracking off next to a tracked
 * change in the same hunk FAILs; the editor tracks every edit while tracking is on.
 */
export function rejectProblems(oi: XmlIndex, op: XmlElementSpan[], si: XmlIndex, sp: XmlElementSpan[], hunks: { o: number[]; s: number[] }[], revs: ReadonlySet<string>): string[] {
  if (!revs.size) return [];
  const out: string[] = [];
  const view = (idx: XmlIndex, ps: XmlElementSpan[]) => ps.map((p, k) => rejectText(idx, p) + (markInserted(idx, p) || k === ps.length - 1 ? "" : "\u2029")).join("");
  for (const h of hunks) {
    if (!h.s.some((j) => holdsRev(si, sp[j]!, revs))) continue;
    const a = view(oi, h.o.map((i) => op[i]!)), b = view(si, h.s.map((j) => sp[j]!));
    if (a !== b) out.push(`rejecting the tracked changes does not give the original text back: "${b.slice(0, 50)}" for "${a.slice(0, 50)}"`);
  }
  // Review 14, finding 8: a declared format revision (w:rPrChange) records the run properties the text had, so
  // rejecting it gives the original look back: its old w:rPr is the paired original character's w:rPr.
  const change = /<w:rPrChange\b[^>]*>(<w:rPr\/>|<w:rPr>[\s\S]*?<\/w:rPr>|)<\/w:rPrChange>|<w:rPrChange\b[^>]*\/>/;
  const plain = (x: string) => bare(markless(x.replace(/<w:rPrChange\b[^>]*?(?:\/>|>[\s\S]*?<\/w:rPrChange>)/g, "")));
  for (const h of hunks) {
    const A = h.o.flatMap((i) => wordChars(oi, op[i]!, i)), B = h.s.flatMap((j) => wordChars(si, sp[j]!, j));
    if (!B.some((c) => change.test(c.rPr))) continue;
    let bad = 0, example = "";
    for (const [x, y] of align(A.map((c) => c.ch), B.map((c) => c.ch)).pairs) {
      const m = change.exec(B[y]!.rPr);
      if (!m || !revs.has(/\sw:id="([^"]*)"/.exec(m[0])?.[1] ?? "\u0000") || /<w:rPrChange\b/.test(A[x]!.rPr)) continue;
      if (plain(m[1] ?? "") !== plain(A[x]!.rPr)) (bad++, (example ||= `"${A[x]!.ch}" was ${plain(A[x]!.rPr) || "(no w:rPr)"}, recorded ${m[1] || "(none)"}`.slice(0, 120)));
    }
    if (bad) out.push(`${bad} characters whose format revision does not record the format they had, e.g. ${example}`);
  }
  return out;
}
