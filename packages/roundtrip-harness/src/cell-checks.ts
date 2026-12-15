/**
 * L12 checks on the cells and shapes a save writes (review 11, findings 4 and 6; review 12,
 * findings 1, 3 and 9), each one problem per cell or shape: shapes counted against the original
 * by the caller, formulas compared per cell here.
 */
import { indexXml, type XmlElementSpan, type XmlIndex } from "@ooxml-editor/opc-patch";
import { formulaIssue } from "./formula-grammar.js";
import { engineVerdicts } from "./formulas.js";

const local = (n: string) => n.slice(n.indexOf(":") + 1);
const unescape = (t: string) => t.replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, "&");
const parse = (t: string | null): XmlIndex | null => {
  if (t === null) return null;
  try {
    return indexXml(t);
  } catch {
    return null;
  }
};

/** Cell address -> formula text, for a worksheet part. */
function formulas(idx: XmlIndex | null): Map<string, string> {
  const out = new Map<string, string>();
  if (!idx || local(idx.elements[0]?.name ?? "") !== "worksheet") return out;
  for (const f of idx.elements) {
    if (local(f.name) !== "f" || f.selfClosing) continue;
    const c = idx.elements[f.parent];
    if (!c || local(c.name) !== "c") continue;
    const t = unescape(idx.text.slice(f.contentStart, f.contentEnd)).trim();
    if (t) out.set(c.attributes.r ?? `#${c.index}`, t);
  }
  return out;
}

/**
 * V8 and review 12, findings 1 and 3, per cell: each formula the save writes or changes (a cell
 * whose formula differs from the original's at that address) must be one Excel reads
 * (formula-grammar.ts: Excel's limits, its grammar, references inside the sheet) and one the XLSX
 * editor's formula engine parses without crashing (formulas.ts). A formula that fails only the
 * engine or only the grammar is not new when an original formula of the same shape (references
 * masked: a row or column op moves them) fails the same way, one for one: one the save drops from
 * its place, or one of another changed sheet (a sheet delete or move puts it in this part). The
 * engine is narrower than Excel (it does not take `RATE(48,-200,8000,0,0,)`), and a moved formula
 * stays what it was. A formula past Excel's limits, or one that crashes the engine,
 * is never excused. shortcut: past ASK_MAX written formulas (a row op on a sheet of formulas) the
 * engine is not asked, since it evaluates each one (a full-column VLOOKUP takes long); the grammar
 * still is. Upgrade when the engine offers a parse-only call.
 */
export async function formulaProblems(part: string, was: string | null, now: string | null, others: readonly (string | null)[] = []): Promise<string[]> {
  const o = formulas(parse(was)), s = formulas(parse(now));
  if (!s.size) return [];
  const written = [...s].filter(([a, f]) => o.get(a) !== f).map(([a, f]) => [a, refOk(f)] as const);
  if (!written.length) return [];
  // The excuse pool: this part's original formulas the save drops from their places, and those of
  // the other changed sheets (a sheet delete or move gives a part another sheet's cells).
  const pool = [...[...o].filter(([a, f]) => s.get(a) !== f).map(([, f]) => f), ...others.flatMap((t) => [...formulas(parse(t)).values()])].map(refOk);
  const engine = written.length <= ASK_MAX;
  const issue = async (fs: readonly string[]): Promise<(string | null)[]> => {
    const g = fs.map(formulaIssue);
    const v = engine ? await engineVerdicts(fs.filter((_, i) => g[i] === null)) : new Map();
    return fs.map((f, i) => g[i] ?? (v.get(f) === "crash" ? "crashes the formula engine" : v.get(f) === "unparsable" ? "the formula engine cannot parse it" : null));
  };
  const got = await issue(written.map(([, f]) => f));
  const bad = written.map(([a, f], i) => ({ a, f, why: got[i]! })).filter((x) => x.why !== null);
  if (!bad.length) return [];
  // The excuse: an original formula of the same shape, dropped from its place, failing the same way.
  const shapes = new Set(bad.map((x) => shape(x.f)));
  const cand = pool.filter((f) => shapes.has(shape(f)));
  const left = new Map<string, number>();
  (await issue(cand)).forEach((why, i) => {
    if (why === null || NEVER.test(why)) return;
    const k = shape(cand[i]!) + "\0" + why;
    left.set(k, (left.get(k) ?? 0) + 1);
  });
  const out: string[] = [];
  for (const x of bad) {
    const k = shape(x.f) + "\0" + x.why, n = left.get(k) ?? 0;
    if (!NEVER.test(x.why) && n > 0) left.set(k, n - 1);
    else out.push(`${part}: cell ${x.a}: a formula Excel cannot read (${x.why}): "${x.f.slice(0, 40)}"`);
  }
  return out;
}
const ASK_MAX = 200;
/** Limits and crashes are never excused by an old formula. */
const NEVER = /longer than|nested deeper|more than \d+ arguments|crashes/;
/** A reference a row or column delete removed (#REF!, Sheet1!#REF!, which Excel writes too) is
 * asked as a reference (A1): the engine does not read the sheet-qualified form, and a function that
 * wants a reference (ANCHORARRAY) gives #ERROR! for the literal. A deleted sheet's name becomes
 * #REF! before its cell (#REF!$Z$3, as Excel writes it): that reference is the cell's. */
const refOk = (f: string) => f.replace(/#REF!(?=\$?[A-Za-z]{1,3}\$?\d)/g, "").replace(/(?:(?:'(?:[^']|'')+'|[\p{L}\p{N}_.]+)!)?#REF!/gu, "A1");
/** A formula with its cell and row references masked, which row and column ops move. */
const shape = (f: string) => f.replace(/\$?[A-Za-z]{1,3}\$?\d+|\$?\d+:\$?\d+/g, "R");

/**
 * V11, V12 and review 12, finding 9: the slide's own shapes (not inside a group) have a size of at
 * least MIN_EMU (1 pt) and show at least MIN_EMU of it on the slide in both directions. A shape
 * with no xfrm has no size of its own (0 at the top left), unless it is a placeholder, which takes
 * its layout's.
 */
export function shapeProblems(part: string, slide: string | null, size: { cx: number; cy: number } | null): string[] {
  const idx = parse(slide);
  if (!idx || !size || local(idx.elements[0]?.name ?? "") !== "sld") return [];
  const out: string[] = [];
  const tree = idx.elements.find((e) => local(e.name) === "spTree");
  for (const sh of tree ? idx.children(tree) : []) {
    if (!/^(sp|cxnSp|pic|graphicFrame)$/.test(local(sh.name))) continue;
    const inside = (e: XmlElementSpan) => e.start > sh.start && e.end < sh.end;
    const id = idx.elements.find((e) => inside(e) && local(e.name) === "cNvPr")?.attributes.id ?? "?";
    const xfrm = idx.elements.find((e) => inside(e) && local(e.name) === "xfrm" && /^(spPr|graphicFrame)$/.test(local(idx.elements[e.parent]?.name ?? "")));
    if (!xfrm) {
      const ph = idx.elements.some((e) => inside(e) && local(e.name) === "ph" && local(idx.elements[e.parent]?.name ?? "") === "nvPr");
      if (!ph) out.push(`${part}: shape ${id} has no size`);
      continue;
    }
    const kid = (n: string) => idx.children(xfrm).find((k) => local(k.name) === n)?.attributes ?? {};
    const off = kid("off"), ext = kid("ext");
    const [x, y, cx, cy] = [Number(off.x ?? 0), Number(off.y ?? 0), Number(ext.cx ?? 0), Number(ext.cy ?? 0)];
    // A connector may be a flat line (one side 0); a shape needs both.
    const line = local(sh.name) === "cxnSp";
    const small = (v: number) => !(v >= MIN_EMU);
    if (line ? small(cx) && small(cy) : small(cx) || small(cy)) {
      out.push(`${part}: shape ${id} has no size`);
      continue;
    }
    const seen = (p: number, w: number, slide: number) => Math.min(p + w, slide) - Math.max(p, 0);
    const sx = seen(x, cx, size.cx), sy = seen(y, cy, size.cy);
    if (line ? sx < 0 || sy < 0 || (small(sx) && small(sy)) : small(sx) || small(sy)) out.push(`${part}: shape ${id} lies off the slide`);
  }
  return out;
}
/** 1 pt in EMU: less than this of a shape is not something a person sees. */
const MIN_EMU = 12700;

/** The slide size from the presentation part. */
export function slideSize(presentation: string | null): { cx: number; cy: number } | null {
  const m = /<(?:\w+:)?sldSz\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/.exec(presentation ?? "");
  return m ? { cx: Number(m[1]), cy: Number(m[2]) } : null;
}
