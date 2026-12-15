/**
 * L11 for a chart part after a declared row or column op on a sheet its formulas read (p-xlsx).
 *
 * Key `chartrefs:<row|col>:<at>:<n>:<sheet>` on the chart root: the only change allowed is the op
 * replayed on the references to <sheet> in the original's `c:f` / `cx:f` formulas (ECMA-376 Part 1,
 * 21.2.2.65), everything outside those formulas byte for byte. Replayed here, apart from the editor
 * (xlsx-editor/src/chart-refs.ts, which uses the cell formulas' shifter):
 * - insert n at `at` (1-based): an index at or after it moves by n (a range the op is inside grows);
 * - delete -n from `at`: an index after the band moves back; a range's first index inside the band goes
 *   to the band's start, its last to the row or column before it; a reference all inside the band is not
 *   something this key allows (Excel would write #REF!).
 */
import type { XmlElementSpan, XmlIndex } from "@ooxml-editor/opc-patch";

const local = (n: string) => n.slice(n.indexOf(":") + 1);
const unescape = (s: string) => s.replace(/&(lt|gt|amp|quot|apos|#\d+|#x[0-9a-f]+);/gi, (m, e: string) => ({ lt: "<", gt: ">", amp: "&", quot: '"', apos: "'" })[e.toLowerCase() as "lt"] ?? (e[1]?.toLowerCase() === "x" ? String.fromCodePoint(parseInt(e.slice(2), 16)) : String.fromCodePoint(Number(e.slice(1)))));
const colNum = (s: string) => [...s.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
const colName = (n: number) => {
  let s = "";
  for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
};

export function parseChartRefsKey(k: string): { axis: "row" | "col"; at: number; n: number; sheet: string } | null {
  const m = /^chartrefs:(row|col):(\d+):(-?\d+):(.+)$/.exec(k);
  return m && Number(m[3]) !== 0 ? { axis: m[1] as "row" | "col", at: Number(m[2]), n: Number(m[3]), sheet: m[4]! } : null;
}

type Op = NonNullable<ReturnType<typeof parseChartRefsKey>>;

/** A 1-based index pair after the op, or null when the op deletes all of it. */
function span(lo: number, hi: number, op: Op): [number, number] | null {
  if (op.n > 0) return [lo >= op.at ? lo + op.n : lo, hi >= op.at ? hi + op.n : hi];
  const last = op.at - op.n - 1;
  if (lo >= op.at && hi <= last) return null;
  return [lo > last ? lo + op.n : lo >= op.at ? op.at : lo, hi > last ? hi + op.n : hi >= op.at ? op.at - 1 : hi];
}

const REF = /((?:'(?:[^']|'')+'|[A-Za-z_\u00a0-\uffff][\w.\u00a0-\uffff]*)!)(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?::(\$?)([A-Za-z]{1,3})(\$?)(\d+))?/g;

/** The formula with the op applied to its references to op.sheet, or null when one is deleted whole. */
export function replayFormula(f: string, op: Op): string | null {
  let gone = false;
  const out = f.replace(REF, (m, pre: string, d1: string, c1: string, d2: string, r1: string, d3?: string, c2?: string, d4?: string, r2?: string) => {
    const name = pre.slice(0, -1).replace(/^'(.*)'$/, "$1").replace(/''/g, "'");
    if (name.toUpperCase() !== op.sheet.toUpperCase()) return m;
    const a = { c: colNum(c1), r: Number(r1) }, b = c2 ? { c: colNum(c2), r: Number(r2) } : { ...a };
    const [lo, hi] = op.axis === "row" ? [a.r, b.r] : [a.c, b.c];
    const s = span(Math.min(lo, hi), Math.max(lo, hi), op);
    if (!s) return (gone = true), m;
    if (op.axis === "row") [a.r, b.r] = lo <= hi ? s : [s[1], s[0]];
    else [a.c, b.c] = lo <= hi ? s : [s[1], s[0]];
    const one = `${pre}${d1}${colName(a.c)}${d2}${a.r}`;
    return c2 ? `${one}:${d3}${colName(b.c)}${d4}${b.r}` : one;
  });
  return gone ? null : out;
}

/** L11 problems of a chart root declared with a `chartrefs:` key. */
export function checkChartRefs(oi: XmlIndex, oe: XmlElementSpan, si: XmlIndex, se: XmlElementSpan, keys: readonly string[]): string[] {
  const ops = keys.map(parseChartRefsKey);
  if (ops.length !== 1 || !ops[0]) return [`<${oe.name}>: declare one chartrefs:<row|col>:<at>:<n>:<sheet> key, and no other`];
  const op = ops[0];
  const fs = (idx: XmlIndex, root: XmlElementSpan) => idx.elements.filter((e) => local(e.name) === "f" && !e.selfClosing && e.start >= root.start && e.end <= root.end);
  const fo = fs(oi, oe), fsv = fs(si, se);
  if (fo.length !== fsv.length) return [`<${oe.name}>: ${fo.length} chart formulas became ${fsv.length}`];
  // Outside the formulas' text, byte for byte.
  const outside = (idx: XmlIndex, root: XmlElementSpan, list: XmlElementSpan[]) => {
    let t = "", at = root.start;
    for (const f of list) (t += idx.text.slice(at, f.contentStart) + "\u0000"), (at = f.contentEnd);
    return t + idx.text.slice(at, root.end);
  };
  if (outside(oi, oe, fo) !== outside(si, se, fsv)) return [`<${oe.name}> changed outside its chart formulas`];
  for (let i = 0; i < fo.length; i++) {
    const was = unescape(oi.text.slice(fo[i]!.contentStart, fo[i]!.contentEnd));
    const now = unescape(si.text.slice(fsv[i]!.contentStart, fsv[i]!.contentEnd));
    const want = replayFormula(was, op);
    if (want === null) return [`chart formula ${was}: the ${op.axis} op deletes it whole`];
    if (want !== now) return [`chart formula ${was} became ${now}, not ${want}`];
  }
  return [];
}
