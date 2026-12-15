import type { XmlElementSpan, XmlIndex } from "@ooxml-editor/opc-patch";

/**
 * f3 allowances for the DOCX editor's feature operations (docs/handover/f3.md). Each one is keyed
 * to a declared operation and lets only that change through; nothing here is used without its key.
 *
 * Property keys (formatting other than B/I/U and lists):
 *   pp:<prop>:p:<n> / pp:<prop>:+<k>  paragraph n (k new ones) may change only that w:pPr child,
 *                                     prop one of PP_PROPS (direct children of w:pPr only)
 *   rp:<prop>:p:<n> / rp:<prop>:+<k>  runs of paragraph n may differ only in that w:rPr child,
 *                                     prop one of RP_PROPS (sz covers w:sz and w:szCs)
 *   ...:p:<n>@<a>-<b>                 (rpr: and rp:, review 13) only on characters a..b of paragraph n,
 *                                     the selection (docx-scope.ts)
 */

export const PP_PROPS = new Set(["pStyle", "jc", "spacing", "ind"]);
export const RP_PROPS = new Set(["rFonts", "sz", "color", "highlight"]);

/** "biu" (rpr:), "numPr" (ppr:) and the f3 property names: what a format key frees. */
export type Freed = ReadonlySet<string>;

const el = (name: string) => new RegExp(`<w:${name}(?=[\\s/>])[^>]*\\/>|<w:${name}(?=[\\s>])[^>]*>[\\s\\S]*?<\\/w:${name}>`, "g");
const BIU = /<w:(b|bCs|i|iCs|u)\b[^>]*\/>/g;

/** A w:rPr without the children the declared keys free. */
export function stripRPr(x: string, free: Freed): string {
  let s = x;
  if (free.has("biu")) s = s.replace(BIU, "");
  // link:<r:id> in the paragraph: its runs may take or lose the link look (w:rStyle, w:color, w:u).
  if (free.has("link")) s = s.replace(el("rStyle"), "").replace(el("color"), "").replace(el("u"), "");
  for (const p of free) {
    if (!RP_PROPS.has(p)) continue;
    s = s.replace(el(p), "");
    if (p === "sz") s = s.replace(el("szCs"), "");
  }
  return s;
}

/** A w:pPr without the direct children the declared keys free (its mark's w:rPr and w:pPrChange are left as they are). */
export function stripPPr(x: string, free: Freed): string {
  if (!free.size) return x;
  // Keep nested property lists out of reach: a mark's w:rPr has its own w:spacing.
  const keep: string[] = [];
  let s = x.replace(/<w:rPr\b[\s\S]*?<\/w:rPr>|<w:pPrChange\b[\s\S]*?<\/w:pPrChange>|<w:sectPr\b[\s\S]*?<\/w:sectPr>/g, (m) => `\u0000${keep.push(m) - 1}\u0000`);
  if (free.has("numPr")) s = s.replace(/<w:numPr\b[^>]*\/>|<w:numPr>[\s\S]*?<\/w:numPr>/g, "");
  for (const p of free) if (PP_PROPS.has(p)) s = s.replace(el(p), "");
  return s.replace(/\u0000(\d+)\u0000/g, (_m, k: string) => keep[Number(k)]!);
}

/**
 * Id keys (f3): what an edit added or resolved, named by its id in the part.
 *   rev:<w:id>      a revision (w:ins, w:del, w:rPrChange, w:pPrChange, a paragraph mark's
 *                   w:ins/w:del) with that id may appear or go; a rejected property change's old
 *                   w:rPr / w:pPr may come back as the run's or paragraph's own
 *   comment:<w:id>  that comment's w:commentRangeStart/End and w:commentReference may appear or go
 *   link:<r:id>     a w:hyperlink with that relationship id may appear or go (its runs may take
 *                   only w:rStyle, w:color, w:u)
 *   drawing:<id>    a w:drawing whose wp:docPr has that id may appear, go or change
 *   fn:<w:id>       that footnote's w:footnoteReference may appear or go (its run may have only the
 *                   reference's look); the note itself is footnotes.xml's footnote:<w:id>
 * Everything else about the paragraphs is checked as before.
 */
export interface IdKeys {
  revs: Set<string>;
  comments: Set<string>;
  links: Set<string>;
  drawings: Set<string>;
  notes: Set<string>;
}
export function readIdKeys(changed: readonly string[]): IdKeys {
  const k: IdKeys = { revs: new Set(), comments: new Set(), links: new Set(), drawings: new Set(), notes: new Set() };
  for (const c of changed) {
    const m = /^(rev|comment|link|drawing|fn):([^,{}\s]+)$/.exec(c);
    if (!m) continue;
    ({ rev: k.revs, comment: k.comments, link: k.links, drawing: k.drawings, fn: k.notes })[m[1] as "rev"].add(m[2]!);
  }
  return k;
}
export const noIds = (k: IdKeys) => !k.revs.size && !k.comments.size && !k.links.size && !k.drawings.size && !k.notes.size;

/** Is this marker element one a declared id key covers? */
export function declaredMarker(k: IdKeys): (idx: XmlIndex, e: XmlElementSpan) => boolean {
  if (noIds(k)) return () => false;
  return (idx, e) => {
    const n = e.name, a = e.attributes;
    if (/^w:(ins|del|rPrChange|pPrChange)$/.test(n)) return k.revs.has(a["w:id"] ?? "\u0000");
    if (/^w:(commentRangeStart|commentRangeEnd|commentReference)$/.test(n)) return k.comments.has(a["w:id"] ?? "\u0000");
    if (n === "w:footnoteReference") return k.notes.has(a["w:id"] ?? "\u0000");
    if (n === "w:hyperlink") {
      const rid = Object.entries(a).find(([x]) => /^[\w.-]+:id$/.test(x) && !x.startsWith("xmlns") && x !== "w:id")?.[1];
      return !!rid && k.links.has(rid);
    }
    if (n === "w:drawing") {
      const pr = idx.elements.find((x) => x.start > e.start && x.end < e.end && /(^|:)docPr$/.test(x.name));
      return !!pr && k.drawings.has(pr.attributes.id ?? "\u0000");
    }
    return false;
  };
}

const idIn = (ids: ReadonlySet<string>, x: string) => {
  const m = /\sw:id="([^"]*)"/.exec(x);
  return !!m && ids.has(m[1]!);
};
/** Declared revisions out of a w:rPr / w:pPr: the change records, and a mark's own w:ins / w:del. */
export function dropDeclaredRevs(x: string, revs: ReadonlySet<string>): string {
  if (!revs.size) return x;
  return x
    .replace(/<w:(rPrChange|pPrChange)\b[^>]*?(?:\/>|>[\s\S]*?<\/w:\1>)/g, (m) => (idIn(revs, m) ? "" : m))
    .replace(/<w:(ins|del)\b[^>]*\/>/g, (m) => (idIn(revs, m) ? "" : m))
    .replace(/<w:rPr><\/w:rPr>(?=<\/w:pPr>)/, "");
}
/** What a rejected declared property change puts back: the old w:rPr / the old direct w:pPr (with the mark and section kept). */
export function rejectedProps(x: string, revs: ReadonlySet<string>): string[] {
  if (!revs.size) return [];
  const out: string[] = [];
  const r = /<w:rPrChange\b[^>]*>(<w:rPr\/>|<w:rPr>[\s\S]*?<\/w:rPr>)<\/w:rPrChange>/.exec(x);
  if (r && idIn(revs, r[0]) && x.startsWith("<w:rPr")) out.push(r[1] === "<w:rPr/>" ? "" : r[1]!);
  const p = /<w:pPrChange\b[^>]*>(<w:pPr\/>|<w:pPr>[\s\S]*?<\/w:pPr>)<\/w:pPrChange>/.exec(x);
  if (p && idIn(revs, p[0]) && x.startsWith("<w:pPr")) {
    const inner = p[1] === "<w:pPr/>" ? "" : p[1]!.slice(7, -8);
    const kept = (/<w:rPr\b[\s\S]*?<\/w:rPr>/.exec(x.replace(p[0], ""))?.[0] ?? "") + (/<w:sectPr\b[\s\S]*?<\/w:sectPr>/.exec(x)?.[0] ?? "");
    out.push(inner || kept ? `<w:pPr>${inner}${kept}</w:pPr>` : "");
  }
  return out;
}
/** A run that holds only a declared comment's reference mark (its w:rPr aside): Word gives it the CommentReference style. */
export function declaredRefRun(runWithoutRPr: string, k: IdKeys): boolean {
  const m = /^<w:r\b[^>]*><w:(commentReference|footnoteReference) w:id="([^"]*)"\/><\/w:r>$/.exec(runWithoutRPr);
  return !!m && (m[1] === "commentReference" ? k.comments : k.notes).has(m[2]!);
}
/** Does the paragraph hold a w:hyperlink a declared link: key names? */
export function holdsDeclaredLink(idx: XmlIndex, p: XmlElementSpan, k: IdKeys): boolean {
  if (!k.links.size) return false;
  const is = declaredMarker({ ...k, revs: new Set(), comments: new Set(), drawings: new Set(), notes: new Set() });
  return idx.elements.some((e) => e.name === "w:hyperlink" && e.start > p.start && e.end < p.end && is(idx, e));
}
export const markRevDeclared = (revs: ReadonlySet<string>) => (x: string) => idIn(revs, x);

/** Namespaces a declared key may bring into a WordprocessingML part that did not use them (L5): r for a link, r and the DrawingML ones for a picture. */
export const DRAWING_NS = ["http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing", "http://schemas.openxmlformats.org/drawingml/2006/main", "http://schemas.openxmlformats.org/drawingml/2006/picture"];
export const REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export function keyedNamespaces(changed: readonly string[]): Set<string> {
  const k = readIdKeys(changed);
  return new Set([...(k.links.size || k.drawings.size ? [REL_NS] : []), ...(k.drawings.size ? DRAWING_NS : [])]);
}

export interface FormatKeys {
  /** Original paragraph n -> what its run / paragraph properties may change. */
  r: Map<number, Set<string>>;
  p: Map<number, Set<string>>;
  /** Review 13, finding 1: of `r`, what keys without a range free (the whole paragraph), and the ranged ones (the selection). */
  whole: Map<number, Set<string>>;
  ranges: Map<number, { free: string; a: number; b: number }[]>;
  /** New paragraphs: one entry per key, `n` paragraphs that may take `free`. */
  plusR: { free: Set<string>; n: number }[];
  plusP: { free: Set<string>; n: number }[];
}

/** Read rpr:/ppr: (c6) and rp:/pp: (f3) keys. Returns false for a key that is none of them. */
export function readFormatKey(k: string, f: FormatKeys): boolean {
  const add = (m: Map<number, Set<string>>, n: number, what: string) => m.set(n, new Set([...(m.get(n) ?? []), what]));
  // Review 13, finding 1: `@<a>-<b>` after the paragraph: the characters a..b of it the selection held.
  const range = /@(\d+)-(\d+)$/.exec(k);
  if (range) k = k.slice(0, range.index);
  const runKey = (n: number, what: string) => {
    if (range) f.ranges.set(n, [...(f.ranges.get(n) ?? []), { free: what, a: Number(range[1]), b: Number(range[2]) }]);
    else add(f.whole, n, what);
  };
  const old = /^(rpr|ppr):(?:p:(\d+)|\+(\d+)|host:\d+)$/.exec(k);
  if (old) {
    const what = old[1] === "rpr" ? "biu" : "numPr";
    const m = old[1] === "rpr" ? f.r : f.p;
    if (old[2] !== undefined) add(m, Number(old[2]), what);
    if (old[2] !== undefined && old[1] === "rpr") runKey(Number(old[2]), what);
    if (old[3] !== undefined) (old[1] === "rpr" ? f.plusR : f.plusP).push({ free: new Set([what]), n: Number(old[3]) });
    return true;
  }
  const nw = /^(rp|pp):(\w+):(?:p:(\d+)|\+(\d+))$/.exec(k);
  if (!nw) return false;
  const isR = nw[1] === "rp";
  if (!(isR ? RP_PROPS : PP_PROPS).has(nw[2]!)) return false;
  if (nw[3] !== undefined) add(isR ? f.r : f.p, Number(nw[3]), nw[2]!);
  if (nw[3] !== undefined && isR) runKey(Number(nw[3]), nw[2]!);
  if (nw[4] !== undefined) (isR ? f.plusR : f.plusP).push({ free: new Set([nw[2]!]), n: Number(nw[4]) });
  return true;
}
