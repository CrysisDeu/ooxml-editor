/**
 * PPTX tables (a p:graphicFrame holding an a:tbl), read from the slide XML:
 * which cell a point falls in, where a cell is drawn, which cell Tab goes to.
 *
 * Cells are addressed by position: r among the table's a:tr, c among the
 * row's a:tc. Every grid column has an a:tc in every row, so c is also the
 * grid column. A cell covered by another cell's span carries hMerge or vMerge;
 * it is not drawn and is never edited: its origin cell is.
 */
import type { XmlElementSpan, XmlIndex } from "@ooxml-editor/opc-patch";

export interface CellRef {
  r: number;
  c: number;
}

export interface TableCell extends CellRef {
  el: XmlElementSpan;
  gridSpan: number;
  rowSpan: number;
  /** Covered by another cell's span (hMerge / vMerge). */
  hMerge: boolean;
  vMerge: boolean;
}

export interface Table {
  frame: XmlElementSpan;
  id: string;
  /** p:xfrm of the frame, EMU. */
  x: number;
  y: number;
  cx: number;
  cy: number;
  /** Grid column widths and row heights (a:tr h, the minimum), EMU. */
  cols: number[];
  rows: { h: number; cells: TableCell[] }[];
}

const on = (v: string | undefined) => v === "1" || v === "true";
const num = (v: string | undefined, d = 0) => (v === undefined || !Number.isFinite(Number(v)) ? d : Number(v));

/** Every graphicFrame of the slide that holds a table. */
export function slideTables(idx: XmlIndex): Table[] {
  const out: Table[] = [];
  for (const frame of idx.elements.filter((e) => e.name === "p:graphicFrame")) {
    const kids = idx.children(frame);
    const id = kids[0] ? idx.children(kids[0]).find((k) => k.name === "p:cNvPr")?.attributes.id : undefined;
    const tbl = idx.elements.find((e) => e.name === "a:tbl" && e.start > frame.start && e.end < frame.end);
    if (!id || !tbl) continue;
    const xfrm = kids.find((k) => k.name === "p:xfrm");
    const off = xfrm ? idx.children(xfrm).find((k) => k.name === "a:off") : undefined;
    const ext = xfrm ? idx.children(xfrm).find((k) => k.name === "a:ext") : undefined;
    const grid = idx.children(tbl).find((k) => k.name === "a:tblGrid");
    const cols = grid ? idx.children(grid).filter((k) => k.name === "a:gridCol").map((g) => num(g.attributes.w)) : [];
    const rows = idx.children(tbl).filter((k) => k.name === "a:tr").map((tr, r) => ({
      h: num(tr.attributes.h),
      cells: idx.children(tr).filter((k) => k.name === "a:tc").map((el, c) => ({
        r, c, el,
        gridSpan: Math.max(1, num(el.attributes.gridSpan, 1)),
        rowSpan: Math.max(1, num(el.attributes.rowSpan, 1)),
        hMerge: on(el.attributes.hMerge),
        vMerge: on(el.attributes.vMerge),
      })),
    }));
    out.push({ frame, id, x: num(off?.attributes.x), y: num(off?.attributes.y), cx: num(ext?.attributes.cx), cy: num(ext?.attributes.cy), cols, rows });
  }
  return out;
}

export function findTable(idx: XmlIndex, id: string): Table | null {
  return slideTables(idx).find((t) => t.id === id) ?? null;
}

export function cellAt(t: Table, ref: CellRef): TableCell | null {
  return t.rows[ref.r]?.cells[ref.c] ?? null;
}

/** The cell that draws (r, c): itself, or the cell whose span covers it. */
export function originOf(t: Table, ref: CellRef): TableCell | null {
  let cell = cellAt(t, ref);
  for (let guard = 0; cell && (cell.hMerge || cell.vMerge) && guard < 10_000; guard++) cell = cellAt(t, cell.hMerge ? { r: cell.r, c: cell.c - 1 } : { r: cell.r - 1, c: cell.c });
  return cell;
}

/** The next (dir 1) or previous (dir -1) drawn cell in reading order, or null at the table's end. */
export function stepCell(t: Table, ref: CellRef, dir: 1 | -1): TableCell | null {
  const all = t.rows.flatMap((row) => row.cells).filter((c) => !c.hMerge && !c.vMerge);
  const i = all.findIndex((c) => c.r === ref.r && c.c === ref.c);
  return i < 0 ? null : (all[i + dir] ?? null);
}

/**
 * Row tops and bottoms as drawn, EMU. A row grows past its `h` to fit its
 * text, so the viewer's cell rectangles (from its text runs) win where a row
 * has text; a row with none keeps its `h` below the row above.
 */
export function rowEdges(t: Table, drawn: ReadonlyMap<number, { top: number; height: number }>): { top: number; bottom: number }[] {
  const out: { top: number; bottom: number }[] = [];
  let y = t.y;
  t.rows.forEach((row, r) => {
    const d = drawn.get(r);
    const top = d?.top ?? y;
    const next = drawn.get(r + 1)?.top;
    const bottom = next !== undefined && next > top ? next : top + Math.max(row.h, d?.height ?? 0);
    out.push({ top, bottom });
    y = bottom;
  });
  return out;
}

/** Column left and right edges, EMU. */
export function colEdges(t: Table): { left: number; right: number }[] {
  let x = t.x;
  return t.cols.map((w) => {
    const e = { left: x, right: x + w };
    x += w;
    return e;
  });
}

/** The grid cell under a point (EMU), or null outside the grid. */
export function hitCell(t: Table, rows: { top: number; bottom: number }[], pt: { x: number; y: number }): CellRef | null {
  const c = colEdges(t).findIndex((e) => pt.x >= e.left && pt.x < e.right);
  const r = rows.findIndex((e) => pt.y >= e.top && pt.y < e.bottom);
  return c < 0 || r < 0 ? null : { r, c };
}

/** A drawn cell's rectangle (spans included), EMU. */
export function cellBox(t: Table, rows: { top: number; bottom: number }[], cell: TableCell): { x: number; y: number; cx: number; cy: number } {
  const cols = colEdges(t);
  const c0 = cols[cell.c], c1 = cols[Math.min(cols.length - 1, cell.c + cell.gridSpan - 1)];
  const r0 = rows[cell.r], r1 = rows[Math.min(rows.length - 1, cell.r + cell.rowSpan - 1)];
  return { x: c0?.left ?? t.x, y: r0?.top ?? t.y, cx: (c1?.right ?? t.x + t.cx) - (c0?.left ?? t.x), cy: (r1?.bottom ?? t.y + t.cy) - (r0?.top ?? t.y) };
}

/** A cell's text margins (a:tcPr marL/marR/marT/marB, EMU) and vertical anchor. */
export function cellMargins(idx: XmlIndex, cell: TableCell): { l: number; r: number; t: number; b: number; anchor: string } {
  const pr = idx.children(cell.el).find((k) => k.name === "a:tcPr")?.attributes ?? {};
  return { l: num(pr.marL, 91440), r: num(pr.marR, 91440), t: num(pr.marT, 45720), b: num(pr.marB, 45720), anchor: pr.anchor ?? "t" };
}
