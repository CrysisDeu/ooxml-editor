/**
 * L11 for a table part after a declared row or column op on its sheet (p-xlsx).
 *
 * Key `tables:<row|col>:<at>:<n>` on the table root: the only change allowed is the op replayed on the
 * `ref` of `table`, `autoFilter`, `sortState` and `sortCondition` (ECMA-376 Part 1, 18.5.1.2, 18.3.1.2,
 * 18.3.1.92, 18.3.1.91); everything else byte for byte. Replayed here, apart from the editor
 * (xlsx-editor/src/tables-move.ts): an index at or after an inserted band moves by its size (a table the
 * band is inside grows); after a deleted band it moves back, a first index inside the band goes to its
 * start, a last one to the index before it. A range the op deletes whole is not allowed.
 */
import type { XmlElementSpan, XmlIndex } from "@ooxml-editor/opc-patch";

const local = (n: string) => n.slice(n.indexOf(":") + 1);
const RANGED = new Set(["table", "autoFilter", "sortState", "sortCondition"]);
const colNum = (s: string) => [...s.toUpperCase()].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);

function parse(ref: string): number[] | null {
  const m = /^\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/i.exec(ref);
  if (!m) return null;
  const c1 = colNum(m[1]!), r1 = Number(m[2]), c2 = m[3] ? colNum(m[3]) : c1, r2 = m[4] ? Number(m[4]) : r1;
  return [Math.min(r1, r2), Math.min(c1, c2), Math.max(r1, r2), Math.max(c1, c2)]; // top, left, bottom, right
}

export function parseTablesKey(k: string): { axis: "row" | "col"; at: number; n: number } | null {
  const m = /^tables:(row|col):(\d+):(-?\d+)$/.exec(k);
  return m && Number(m[3]) !== 0 ? { axis: m[1] as "row" | "col", at: Number(m[2]), n: Number(m[3]) } : null;
}

function span(lo: number, hi: number, op: { at: number; n: number }): [number, number] | null {
  if (op.n > 0) return [lo >= op.at ? lo + op.n : lo, hi >= op.at ? hi + op.n : hi];
  const last = op.at - op.n - 1;
  if (lo >= op.at && hi <= last) return null;
  return [lo > last ? lo + op.n : lo >= op.at ? op.at : lo, hi > last ? hi + op.n : hi >= op.at ? op.at - 1 : hi];
}

/** L11 problems of a table root declared with a `tables:` key. */
export function checkTables(oi: XmlIndex, oe: XmlElementSpan, si: XmlIndex, se: XmlElementSpan, keys: readonly string[]): string[] {
  const ops = keys.map(parseTablesKey);
  if (ops.length !== 1 || !ops[0]) return [`<${oe.name}>: declare one tables:<row|col>:<at>:<n> key, and no other`];
  const op = ops[0];
  const ranged = (idx: XmlIndex, root: XmlElementSpan) => idx.elements.filter((e) => RANGED.has(local(e.name)) && e.attributes.ref !== undefined && e.start >= root.start && e.end <= root.end);
  const ro = ranged(oi, oe), rs = ranged(si, se);
  if (ro.length !== rs.length) return [`<${oe.name}>: ${ro.length} ranges became ${rs.length}`];
  // Outside the ref values, byte for byte.
  const outside = (idx: XmlIndex, root: XmlElementSpan) => idx.text.slice(root.start, root.end).replace(/(<(?:\w+:)?(?:table|autoFilter|sortState|sortCondition)\b[^>]*?\sref\s*=\s*)("[^"]*"|'[^']*')/g, "$1\u0000");
  if (outside(oi, oe) !== outside(si, se)) return [`<${oe.name}> changed outside its ranges`];
  for (let i = 0; i < ro.length; i++) {
    const g = parse(ro[i]!.attributes.ref!), h = parse(rs[i]!.attributes.ref!);
    if (!g || !h) return [`<${local(ro[i]!.name)}> ref ${ro[i]!.attributes.ref} -> ${rs[i]!.attributes.ref} is not a range`];
    const [a, b] = op.axis === "row" ? [0, 2] : [1, 3];
    const s = span(g[a]!, g[b]!, op);
    if (!s) return [`<${local(ro[i]!.name)}> ref ${ro[i]!.attributes.ref}: the ${op.axis} op deletes it whole`];
    const want = [...g];
    [want[a], want[b]] = s;
    if (want.join() !== h.join()) return [`<${local(ro[i]!.name)}> ref ${ro[i]!.attributes.ref} became ${rs[i]!.attributes.ref}, not what the ${op.axis} op gives`];
  }
  return [];
}

/**
 * L11 for an XML-mapped single cells part (ECMA-376 Part 1, 18.12) after a declared row or column op:
 * key `xmlcells:<row|col>:<at>:<n>` on its root; each `singleXmlCell` `r` moves as a cell does (a deleted
 * one is not allowed); everything else byte for byte.
 */
export function checkXmlCells(oi: XmlIndex, oe: XmlElementSpan, si: XmlIndex, se: XmlElementSpan, keys: readonly string[]): string[] {
  const ops = keys.map((k) => parseTablesKey(k.replace(/^xmlcells:/, "tables:")));
  if (ops.length !== 1 || !ops[0] || !keys[0]!.startsWith("xmlcells:")) return [`<${oe.name}>: declare one xmlcells:<row|col>:<at>:<n> key, and no other`];
  const op = ops[0];
  const cells = (idx: XmlIndex, root: XmlElementSpan) => idx.elements.filter((e) => local(e.name) === "singleXmlCell" && e.start >= root.start && e.end <= root.end);
  const co = cells(oi, oe), cs = cells(si, se);
  if (co.length !== cs.length) return [`<${oe.name}>: ${co.length} mapped cells became ${cs.length}`];
  const outside = (idx: XmlIndex, root: XmlElementSpan) => idx.text.slice(root.start, root.end).replace(/(<(?:\w+:)?singleXmlCell\b[^>]*?\sr\s*=\s*)("[^"]*"|'[^']*')/g, "$1\u0000");
  if (outside(oi, oe) !== outside(si, se)) return [`<${oe.name}> changed outside its cell references`];
  for (let i = 0; i < co.length; i++) {
    const g = parse(co[i]!.attributes.r ?? ""), h = parse(cs[i]!.attributes.r ?? "");
    if (!g || !h) return [`singleXmlCell r ${co[i]!.attributes.r} -> ${cs[i]!.attributes.r} is not a cell`];
    const a = op.axis === "row" ? 0 : 1;
    const s = span(g[a]!, g[a]!, op);
    if (!s) return [`singleXmlCell ${co[i]!.attributes.r}: the ${op.axis} op deletes it`];
    const want = [...g];
    want[a] = want[a + 2] = s[0];
    if (want.join() !== h.join()) return [`singleXmlCell r ${co[i]!.attributes.r} became ${cs[i]!.attributes.r}, not what the ${op.axis} op gives`];
  }
  return [];
}
