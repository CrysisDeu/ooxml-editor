/**
 * Sorting a block of rows. The plan is a list of cell inputs (each moved cell's
 * value or formula and style at its new address), written as one input step, so the
 * engine recalculates every formula that reads the block and undo is one step.
 *
 * A formula in the block moves with its row as Excel moves it (relative references
 * translated by the row offset). That is right only when each relative row in it is the
 * formula's own row: any other relative row would point at another record after the
 * sort, so such a block is refused instead (never a wrong value).
 */
import { inRange, local, toA1, type Range } from "./a1.js";
import { scanFormula, translateFormula } from "./refs.js";
import { RefusedEdit } from "./refused.js";
import { effectiveFormulas } from "./structural.js";
import { cachedValue, type CellValue, type CellXml, type SheetXml, type WorkbookXml } from "./workbook.js";

export interface SortOptions {
  /** Column number (1-based, on the sheet) to sort by. */
  col: number;
  descending?: boolean;
  /** The block's first row is a header and stays. */
  header?: boolean;
}

export interface SortInput {
  ref: string;
  input: string;
  style: number;
  force?: CellValue;
}

/** The block around a single cell: grow while a neighbouring row or column has a value (Excel's current region). */
export function currentRegion(sheet: SheetXml, at: { row: number; col: number }): Range {
  const r: Range = { top: at.row, left: at.col, bottom: at.row, right: at.col };
  const filled = new Set([...sheet.cells.values()].filter((c) => c.f || c.v || c.is).map((c) => `${c.row},${c.col}`));
  const any = (r0: number, r1: number, c0: number, c1: number) => {
    for (let a = Math.max(1, r0); a <= r1; a++) for (let b = Math.max(1, c0); b <= c1; b++) if (filled.has(`${a},${b}`)) return true;
    return false;
  };
  for (let grew = true; grew; ) {
    grew = false;
    if (r.top > 1 && any(r.top - 1, r.top - 1, r.left - 1, r.right + 1)) (r.top--, (grew = true));
    if (r.bottom < 1048576 && any(r.bottom + 1, r.bottom + 1, r.left - 1, r.right + 1)) (r.bottom++, (grew = true));
    if (r.left > 1 && any(r.top - 1, r.bottom + 1, r.left - 1, r.left - 1)) (r.left--, (grew = true));
    if (r.right < 16384 && any(r.top - 1, r.bottom + 1, r.right + 1, r.right + 1)) (r.right++, (grew = true));
    if ((r.bottom - r.top + 1) * (r.right - r.left + 1) > 200000) break;
  }
  return r;
}

/** Why the formula of a cell in row `row` would point elsewhere once its row moves, or null. */
export function sortUnsafe(formula: string, row: number): string | null {
  const scan = scanFormula(formula);
  if (scan.threeD.length) return "a 3-D reference";
  if (scan.structured) return "a table reference";
  for (const p of scan.pieces) {
    const ref = p.ref;
    const rows = ref.kind === "cell" ? [ref.row] : ref.kind === "area" ? [ref.r1, ref.r2] : ref.kind === "rows" ? [ref.a, ref.b] : [];
    // A relative row moves with the record only when every row of the reference is that row:
    // C$2:C7 in row 7 is a running total that would grow or shrink.
    if (rows.some((c) => !c.abs) && rows.some((c) => c.n !== row)) return `a relative reference to another row (${formula.slice(p.start, p.end)})`;
  }
  return null;
}

/** Excel's sort order: numbers, text (ignoring case), booleans, errors; blanks last either way. */
function rank(v: CellValue): number {
  return v.type === "number" ? 0 : v.type === "text" ? 1 : v.type === "bool" ? 2 : v.type === "error" ? 3 : 4;
}
const collator = new Intl.Collator(undefined, { sensitivity: "base", numeric: false });
function compare(a: CellValue, b: CellValue, desc: boolean): number {
  const ra = rank(a), rb = rank(b);
  if (ra === 4 || rb === 4) return ra === rb ? 0 : ra === 4 ? 1 : -1;
  let d = ra - rb;
  if (!d) {
    if (a.type === "number" && b.type === "number") d = a.value - b.value;
    else if (a.type === "text" && b.type === "text") d = collator.compare(a.value, b.value);
    else if (a.type === "bool" && b.type === "bool") d = Number(a.value) - Number(b.value);
    else if (a.type === "error" && b.type === "error") d = 0;
  }
  return desc ? -d : d;
}

/** The input that rewrites a value as it is (text stays text). */
function inputOf(v: CellValue): { input: string; force?: CellValue } {
  if (v.type === "number") return { input: String(v.value) };
  if (v.type === "bool") return { input: v.value ? "TRUE" : "FALSE" };
  if (v.type === "text") return { input: "'" + v.value, force: v };
  if (v.type === "error") return { input: v.value, force: v };
  return { input: "" };
}

export function planSort(wb: WorkbookXml, sheet: SheetXml, range: Range, opt: SortOptions, untrusted: ReadonlySet<string>): { inputs: SortInput[]; moved: number } {
  if (opt.col < range.left || opt.col > range.right) throw new RefusedEdit("The sort column is outside the selected block.");
  const top = range.top + (opt.header ? 1 : 0);
  if (top >= range.bottom) throw new RefusedEdit("Select at least two rows to sort.");
  if ((range.bottom - top + 1) * (range.right - range.left + 1) > 20000) throw new RefusedEdit("Sorting is limited to 20000 cells at a time.");
  const block: Range = { ...range, top };
  for (const m of sheet.merges) if (m.top <= block.bottom && m.bottom >= block.top && m.left <= block.right && m.right >= block.left) throw new RefusedEdit("The block has merged cells; sorting them is not supported.");
  for (const r of sheet.rows) if (r.r >= block.top && r.r <= block.bottom && /^(1|true)$/.test(r.el.attributes.hidden ?? "")) throw new RefusedEdit(`Row ${r.r} is hidden; show the hidden rows (or clear the filter) before sorting.`);
  // Cell-bound parts that would not move with their cells.
  const idx = sheet.index;
  for (const e of idx.children(idx.elements[0]!)) {
    const n = local(e.name);
    if (n === "hyperlinks") throw new RefusedEdit("The sheet has hyperlinks; sorting would leave them on the wrong cells, so it is not supported here.");
    if (n === "legacyDrawing") throw new RefusedEdit("The sheet has notes or controls; sorting would leave them on the wrong cells, so it is not supported here.");
  }
  const eff = effectiveFormulas(sheet);
  const cells = new Map<string, CellXml>();
  for (const c of sheet.cells.values()) {
    if (!inRange(block, c)) continue;
    cells.set(c.ref, c);
    if (c.f?.t === "array" || c.f?.t === "dataTable") throw new RefusedEdit(`${c.ref} holds an array formula or data table; sorting it is not supported.`);
    const f = c.f ? eff.get(c.ref) : undefined;
    if (c.f && f === undefined) throw new RefusedEdit(`The formula in ${c.ref} cannot be read; sorting is not supported here.`);
    const why = f !== undefined ? sortUnsafe(f, c.row) : null;
    if (why) throw new RefusedEdit(`The formula in ${c.ref} has ${why}; sorting would change what it computes, so it is refused.`);
  }
  const rows = Array.from({ length: block.bottom - block.top + 1 }, (_, i) => block.top + i);
  const keyOf = (r: number): CellValue => {
    const c = cells.get(toA1({ row: r, col: opt.col }));
    // A formula whose saved value may be stale would sort on a value Excel would not show.
    if (c?.f && untrusted.has(c.ref)) throw new RefusedEdit(`${c.ref} is marked "not recalculated"; its value may be stale, so the block is not sorted by it.`);
    return c ? cachedValue(c, wb.sst) : { type: "empty", value: null };
  };
  const keys = new Map(rows.map((r) => [r, keyOf(r)]));
  const order = [...rows].sort((a, b) => compare(keys.get(a)!, keys.get(b)!, !!opt.descending) || a - b);
  const inputs: SortInput[] = [];
  let moved = 0;
  order.forEach((from, i) => {
    const to = block.top + i;
    if (from === to) return;
    moved++;
    for (let col = block.left; col <= block.right; col++) {
      const src = cells.get(toA1({ row: from, col }));
      const dst = cells.get(toA1({ row: to, col }));
      const ref = toA1({ row: to, col });
      if (!src && !dst) continue;
      const style = src?.s ?? 0;
      const f = src?.f ? eff.get(src.ref) : undefined;
      if (f !== undefined) inputs.push({ ref, input: "=" + translateFormula(f, to - from, 0), style });
      else if (src) inputs.push({ ref, ...inputOf(cachedValue(src, wb.sst)), style });
      else inputs.push({ ref, input: "", style: 0 });
    }
  });
  if (!moved) throw new RefusedEdit("The rows are already in that order.");
  return { inputs, moved };
}
