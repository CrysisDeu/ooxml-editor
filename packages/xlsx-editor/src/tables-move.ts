/**
 * Tables follow a row or column insert or delete on their sheet (p-xlsx).
 *
 * A table part (ECMA-376 Part 1, 18.5) holds its range in `ref` on `table`, `autoFilter` and `sortState`
 * (and each `sortCondition`). As Excel does, the ranges move with the op; rows inserted inside the table
 * grow it, rows deleted inside shrink it (refs.ts shiftSpan, the rule cell references use).
 * Declared as `tables:<row|col>:<at>:<n>` on the table root; the harness replays the op on the original
 * (roundtrip-harness/src/xlsx-tables.ts) and allows nothing else.
 *
 * Refused, as Excel refuses or as it would need new table columns: columns inserted or deleted inside a
 * table; rows deleted over its header row or its totals row; an op that leaves it no data row.
 */
import type { OpcPackage, TextEdit, XmlIndex } from "@ooxml-editor/opc-patch";
import { local, parseRange, rangeToA1 } from "./a1.js";
import { CannotMove, shiftSpan, type StructOp } from "./refs.js";
import { readRels, type SheetXml } from "./workbook.js";

const startTag = (idx: XmlIndex, i: number) => {
  const e = idx.elements[i]!;
  return idx.text.slice(e.start, e.selfClosing ? e.end : e.contentStart);
};

export async function planTablesMove(pkg: OpcPackage, sheet: SheetXml, op: StructOp): Promise<{ part: string; edits: TextEdit[]; declared: string; keys: string[] }[]> {
  const out: { part: string; edits: TextEdit[]; declared: string; keys: string[] }[] = [];
  const n = op.delete ? -op.count : op.count;
  const last = op.at + op.count - 1;
  for (const r of await readRels(pkg, sheet.part)) {
    if (r.external || !r.type.endsWith("/table") || !pkg.entries.some((e) => e.name === r.target)) continue;
    const idx = await pkg.indexXml(r.target);
    const root = idx.elements[0]!;
    const t = parseRange(root.attributes.ref ?? "");
    const name = root.attributes.displayName ?? root.attributes.name ?? r.target;
    if (!t) throw new CannotMove(`Table "${name}" has no range Excel can read; inserting or deleting is not supported then.`);
    const [lo, hi] = op.axis === "row" ? [t.top, t.bottom] : [t.left, t.right];
    if (op.axis === "col") {
      const inside = op.delete ? op.at <= hi && last >= lo : op.at > lo && op.at <= hi;
      if (inside) throw new CannotMove(`Table "${name}" spans the columns; inserting or deleting columns inside a table is not supported (it would add or remove table columns).`);
    } else if (op.delete && op.at <= hi && last >= lo) {
      const header = Number(root.attributes.headerRowCount ?? 1) > 0;
      const totals = Number(root.attributes.totalsRowCount ?? 0) > 0;
      if (header && op.at <= lo) throw new CannotMove(`The rows to delete hold the header row of table "${name}"; Excel does not allow that.`);
      if (totals && last >= hi) throw new CannotMove(`The rows to delete hold the totals row of table "${name}"; deleting them is not supported.`);
      const left = hi - lo + 1 - (Math.min(last, hi) - Math.max(op.at, lo) + 1);
      if (left < (header ? 2 : 1) + (totals ? 1 : 0)) throw new CannotMove(`Deleting the rows would leave table "${name}" with no data row.`);
    }
    const edits: TextEdit[] = [];
    for (const e of idx.elements) {
      if (!["table", "autoFilter", "sortState", "sortCondition"].includes(local(e.name)) || e.attributes.ref === undefined) continue;
      const g = parseRange(e.attributes.ref);
      if (!g) throw new CannotMove(`Table "${name}" has a range Excel cannot read (${e.attributes.ref}); inserting or deleting is not supported then.`);
      const s = op.axis === "row" ? shiftSpan(g.top, g.bottom, op) : shiftSpan(g.left, g.right, op);
      if (!s) throw new CannotMove(`A sort or filter range of table "${name}" would be deleted whole; deleting is not supported then.`);
      const ng = op.axis === "row" ? { ...g, top: s[0], bottom: s[1] } : { ...g, left: s[0], right: s[1] };
      if (ng.top === g.top && ng.bottom === g.bottom && ng.left === g.left && ng.right === g.right) continue;
      const ref = rangeToA1(ng);
      const tag = startTag(idx, e.index);
      edits.push({ start: e.start, end: e.start + tag.length, insert: tag.replace(/(\sref\s*=\s*)("[^"]*"|'[^']*')/, `$1"${ref}"`) });
    }
    if (edits.length) out.push({ part: r.target, edits, declared: root.name, keys: [`tables:${op.axis}:${op.at}:${n}`] });
  }
  return out;
}

/**
 * XML-mapped single cells (ECMA-376 Part 1, 18.12.1.2 singleXmlCell `r`) follow the op as their cells do.
 * Declared as `xmlcells:<row|col>:<at>:<n>` on the part's root; the harness replays it
 * (roundtrip-harness/src/xlsx-tables.ts). A mapped cell the op deletes is refused (the map would lose it).
 */
export async function planXmlCellsMove(pkg: OpcPackage, sheet: SheetXml, op: StructOp): Promise<{ part: string; edits: TextEdit[]; declared: string; keys: string[] }[]> {
  const out: { part: string; edits: TextEdit[]; declared: string; keys: string[] }[] = [];
  const n = op.delete ? -op.count : op.count;
  for (const r of await readRels(pkg, sheet.part)) {
    if (r.external || !r.type.endsWith("/tableSingleCells") || !pkg.entries.some((e) => e.name === r.target)) continue;
    const idx = await pkg.indexXml(r.target);
    const edits: TextEdit[] = [];
    for (const e of idx.elements) {
      if (local(e.name) !== "singleXmlCell") continue;
      const a = parseRange(e.attributes.r ?? "");
      if (!a || a.top !== a.bottom || a.left !== a.right) throw new CannotMove(`An XML-mapped cell has the reference "${e.attributes.r}"; inserting or deleting is not supported then.`);
      const s = op.axis === "row" ? shiftSpan(a.top, a.top, op) : shiftSpan(a.left, a.left, op);
      if (!s) throw new CannotMove(`An XML-mapped cell (${e.attributes.r}) is in the ${op.axis === "row" ? "rows" : "columns"} to delete; deleting them is not supported then.`);
      const ref = rangeToA1(op.axis === "row" ? { ...a, top: s[0], bottom: s[0] } : { ...a, left: s[0], right: s[0] });
      if (ref === e.attributes.r) continue;
      const tag = startTag(idx, e.index);
      edits.push({ start: e.start, end: e.start + tag.length, insert: tag.replace(/(\sr\s*=\s*)("[^"]*"|'[^']*')/, `$1"${ref}"`) });
    }
    if (edits.length) out.push({ part: r.target, edits, declared: idx.elements[0]!.name, keys: [`xmlcells:${op.axis}:${op.at}:${n}`] });
  }
  return out;
}
