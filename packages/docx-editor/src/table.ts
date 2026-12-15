/**
 * Table structure (f3): insert a table; add and delete rows and columns; merge cells
 * of one row and split them again; set a column's width. A table is read into rows
 * and cells that keep their source text; an operation changes the model and the
 * table is written back, untouched rows and cells byte for byte. Each operation is
 * recorded as an L11 key the harness replays (roundtrip-harness docx-tables.ts):
 *   tbl:<t>/<k>:trIns:<r>      a row inserted at row r (copy of the row above, row 0: of the row below)
 *   tbl:<t>/<k>:trDel:<r>      row r deleted
 *   tbl:<t>/<k>:colIns:<c>     a grid column inserted at c (cells copy the cell to the left, column 0: to the right)
 *   tbl:<t>/<k>:colDel:<c>     grid column c deleted
 *   tbl:<t>/<k>:w:<c>          grid column c's width (and its one-column cells' w:tcW) changed
 *   tbl:<t>/<k>:merge:<r>:<c>:<n>  in row r the cells over grid columns c..c+n-1 merged into one
 *   tbl:<t>/<k>:split:<r>:<c>  the cell of row r at grid column c split into one cell per grid column
 *   tbl:+<k>                   k new tables (TABLE_TEMPLATE)
 * t is the table's place among the ORIGINAL part's w:tbl, k the operation's order.
 * Tables with vertical merges, or rows and cells holding anything else than the usual
 * children, are refused: their structure is not safe to rearrange.
 */
import { indexXml, type XmlElementSpan, type XmlIndex } from "@ooxml-editor/opc-patch";
import { EditRefused } from "./para.js";

export interface TCell {
  /** Source of the whole w:tc when unchanged; null once changed. */
  raw: string | null;
  open: string;
  tcPr: string;
  /** Everything after the w:tcPr (paragraphs, nested tables, markers). */
  body: string;
  /** Story paragraph indexes the body holds, in order; null for a paragraph this operation creates. */
  from: (number | null)[];
  span: number;
}
export interface TRow {
  raw: string | null;
  open: string;
  pre: string;
  cells: TCell[];
}
export interface TTable {
  open: string;
  tblPr: string;
  grid: { open: string; cols: string[]; close: string; raw: string | null };
  rows: TRow[];
}

const CELL_KIDS = /^w:(tcPr)$/;
const ROW_KIDS = /^w:(tblPrEx|trPr|tc)$/;

const openTag = (t: string, e: XmlElementSpan) => (e.selfClosing ? t.slice(e.start, e.end).replace(/\s*\/>$/, ">") : t.slice(e.start, e.contentStart));
const stripIds = (tag: string) => tag.replace(/\s+[\w.-]+:(paraId|textId)\s*=\s*("[^"]*"|'[^']*')/g, "");
const span = (idx: XmlIndex, tc: XmlElementSpan) => {
  const tcPr = idx.children(tc).find((k) => k.name === "w:tcPr");
  const g = tcPr && idx.children(tcPr).find((k) => k.name === "w:gridSpan");
  return Math.max(1, Number(g?.attributes["w:val"] ?? 1) || 1);
};

/**
 * Read table `tbl` of `idx`. `paraAt(start)` gives the story paragraph index of the
 * paragraph starting at a source offset (a host paragraph counts as one).
 */
export function readTable(idx: XmlIndex, tbl: XmlElementSpan, paraAt: (start: number) => number | undefined): TTable {
  const t = idx.text;
  if (idx.elements.some((e) => e.name === "w:vMerge" && e.start > tbl.start && e.end < tbl.end && !inNested(idx, tbl, e))) throw new EditRefused("this table has vertically merged cells; rearranging it is not supported");
  const kids = idx.children(tbl);
  const bad = kids.find((k) => !/^w:(tblPr|tblGrid|tr)$/.test(k.name));
  if (bad) throw new EditRefused(`this table holds <${bad.name}> between its rows; rearranging it is not supported`);
  const tblPr = kids.find((k) => k.name === "w:tblPr");
  const gridEl = kids.find((k) => k.name === "w:tblGrid");
  if (!gridEl || gridEl.selfClosing) throw new EditRefused("this table has no column grid (w:tblGrid)");
  const gkids = idx.children(gridEl);
  if (gkids.some((k) => k.name !== "w:gridCol")) throw new EditRefused("this table's grid holds a revision; rearranging it is not supported");
  const rows: TRow[] = kids.filter((k) => k.name === "w:tr").map((tr) => {
    const rk = idx.children(tr);
    const odd = rk.find((k) => !ROW_KIDS.test(k.name));
    if (odd) throw new EditRefused(`a row of this table holds <${odd.name}>; rearranging it is not supported`);
    const cells = rk.filter((k) => k.name === "w:tc").map((tc): TCell => {
      const ck = idx.children(tc);
      const tcPr = ck.find((k) => CELL_KIDS.test(k.name));
      const bodyStart = tcPr ? tcPr.end : tc.contentStart;
      const from: (number | null)[] = [];
      for (const e of idx.elements) if (e.name === "w:p" && e.start >= bodyStart && e.end <= tc.end) {
        const n = paraAt(e.start);
        if (n !== undefined) from.push(n);
      }
      return { raw: t.slice(tc.start, tc.end), open: openTag(t, tc), tcPr: tcPr ? t.slice(tcPr.start, tcPr.end) : "", body: tc.selfClosing ? "" : t.slice(bodyStart, tc.contentEnd), from, span: span(idx, tc) };
    });
    const pre = rk.filter((k) => k.name !== "w:tc").map((k) => t.slice(k.start, k.end)).join("");
    return { raw: t.slice(tr.start, tr.end), open: openTag(t, tr), pre, cells };
  });
  return {
    open: openTag(t, tbl),
    tblPr: tblPr ? t.slice(tblPr.start, tblPr.end) : "",
    grid: { open: openTag(t, gridEl), cols: gkids.map((k) => t.slice(k.start, k.end)), close: "</w:tblGrid>", raw: t.slice(gridEl.start, gridEl.end) },
    rows,
  };
}

function inNested(idx: XmlIndex, tbl: XmlElementSpan, e: XmlElementSpan): boolean {
  return idx.elements.some((x) => x.name === "w:tbl" && x !== tbl && x.start > tbl.start && x.end < tbl.end && e.start > x.start && e.end < x.end);
}

export function writeTable(m: TTable): string {
  const grid = m.grid.raw ?? m.grid.open + m.grid.cols.join("") + m.grid.close;
  const rows = m.rows.map((r) => r.raw ?? r.open + r.pre + r.cells.map((c) => c.raw ?? c.open + c.tcPr + c.body + "</w:tc>").join("") + "</w:tr>");
  return m.open + m.tblPr + grid + rows.join("") + "</w:tbl>";
}

/** The grid column each cell of a row starts at. */
export const starts = (r: TRow) => r.cells.reduce<number[]>((a, c, k) => (a.push(k ? a[k - 1]! + r.cells[k - 1]!.span : 0), a), []);
export const gridWidth = (m: TTable, c: number) => Number(/w:w="(\d+)"/.exec(m.grid.cols[c] ?? "")?.[1] ?? 0);

/** A w:tcPr with w:tcW set to `w` twips (dxa), and w:gridSpan set to `n` (1: removed); other children as they are. */
export function cellProps(tcPr: string, o: { w?: number; span?: number; dropVMerge?: boolean }): string {
  let s = tcPr || "<w:tcPr></w:tcPr>";
  if (/^<w:tcPr\s*\/>$/.test(s)) s = "<w:tcPr></w:tcPr>";
  if (o.dropVMerge) s = s.replace(/<w:vMerge\b[^>]*\/>|<w:vMerge\b[^>]*>[\s\S]*?<\/w:vMerge>/g, "");
  if (o.span !== undefined) {
    s = s.replace(/<w:gridSpan\b[^>]*\/>/, "");
    if (o.span > 1) s = insertAfter(s, ["w:cnfStyle", "w:tcW"], `<w:gridSpan w:val="${o.span}"/>`);
  }
  if (o.w !== undefined) {
    const el = `<w:tcW w:w="${o.w}" w:type="dxa"/>`;
    s = /<w:tcW\b[^>]*\/>/.test(s) ? s.replace(/<w:tcW\b[^>]*\/>/, el) : insertAfter(s, ["w:cnfStyle"], el);
  }
  return s === "<w:tcPr></w:tcPr>" ? "" : s;
}
function insertAfter(tcPr: string, after: string[], el: string): string {
  let at = tcPr.indexOf(">") + 1;
  for (const n of after) {
    const m = new RegExp(`<${n}\\b[^>]*/>|<${n}\\b[^>]*>[\\s\\S]*?</${n}>`).exec(tcPr);
    if (m) at = Math.max(at, m.index + m[0].length);
  }
  return tcPr.slice(0, at) + el + tcPr.slice(at);
}

/** An empty paragraph carrying the w:pPr of the first paragraph of a cell body (without a section break). */
export function blankLike(body: string): string {
  const p = /<w:p\b[^>]*?(?:\/>|>([\s\S]*?)<\/w:p>)/.exec(body);
  const pPr = p?.[1] ? (/^<w:pPr\b[\s\S]*?<\/w:pPr>|^<w:pPr\/>/.exec(p[1])?.[0] ?? "") : "";
  return `<w:p>${pPr.replace(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/, "")}</w:p>`;
}
const fresh = (like: TCell, tcPr: string): TCell => ({ raw: null, open: stripIds(like.open), tcPr, body: blankLike(like.body), from: [null], span: 1 });

// ---------- operations (each changes the model; the caller records the key) ----------

export function insertRow(m: TTable, r: number): void {
  const src = m.rows[r > 0 ? r - 1 : 0];
  if (!src) throw new EditRefused("this table has no rows");
  const row: TRow = { raw: null, open: stripIds(src.open), pre: src.pre, cells: src.cells.map((c) => ({ ...fresh(c, cellProps(c.tcPr, { dropVMerge: true })), span: c.span })) };
  m.rows.splice(r, 0, row);
}

export function deleteRow(m: TTable, r: number): (number | null)[] {
  if (m.rows.length <= 1) throw new EditRefused("the last row of a table cannot go; delete the table instead");
  const [row] = m.rows.splice(r, 1);
  return row!.cells.flatMap((c) => c.from);
}

const cols = (m: TTable) => m.grid.cols.length;

export function insertColumn(m: TTable, c: number): void {
  if (c < 0 || c > cols(m)) throw new EditRefused("no such column");
  for (const r of m.rows) {
    const st = starts(r);
    if (st.some((s, k) => s < c && c < s + r.cells[k]!.span)) throw new EditRefused("a merged cell crosses this column; split it first");
  }
  const like = Math.max(0, c - 1);
  m.grid.cols.splice(c, 0, m.grid.cols[like] ?? '<w:gridCol w:w="1000"/>');
  m.grid.raw = null;
  for (const r of m.rows) {
    const st = starts(r);
    let k = st.indexOf(c);
    if (k < 0) k = r.cells.length; // at the end
    const nb = r.cells[c > 0 ? k - 1 : k] ?? r.cells[0]!;
    r.cells.splice(k, 0, fresh(nb, cellProps(nb.tcPr, { span: 1, dropVMerge: true })));
    r.raw = null;
  }
}

export function deleteColumn(m: TTable, c: number): (number | null)[] {
  if (cols(m) <= 1) throw new EditRefused("the last column of a table cannot go; delete the table instead");
  if (c < 0 || c >= cols(m)) throw new EditRefused("no such column");
  const gone: (number | null)[] = [];
  m.grid.cols.splice(c, 1);
  m.grid.raw = null;
  for (const r of m.rows) {
    const st = starts(r);
    const k = st.findIndex((s, x) => s <= c && c < s + r.cells[x]!.span);
    if (k < 0) continue;
    const cell = r.cells[k]!;
    r.raw = null;
    if (cell.span > 1) {
      cell.span--;
      cell.tcPr = cellProps(cell.tcPr, { span: cell.span });
      cell.raw = null;
    } else {
      r.cells.splice(k, 1);
      gone.push(...cell.from);
    }
    if (!r.cells.length) throw new EditRefused("a row would be left with no cell");
  }
  return gone;
}

export function setColumnWidth(m: TTable, c: number, w: number): void {
  if (!Number.isInteger(w) || w < 100 || w > 31680) throw new EditRefused("column width: 100 to 31680 twips");
  if (c < 0 || c >= cols(m)) throw new EditRefused("no such column");
  m.grid.cols[c] = m.grid.cols[c]!.replace(/w:w="\d+"/, `w:w="${w}"`);
  if (!/w:w=/.test(m.grid.cols[c]!)) m.grid.cols[c] = `<w:gridCol w:w="${w}"/>`;
  m.grid.raw = null;
  for (const r of m.rows) {
    const st = starts(r);
    const k = st.indexOf(c);
    if (k < 0 || r.cells[k]!.span !== 1) continue;
    const cell = r.cells[k]!;
    cell.tcPr = cellProps(cell.tcPr, { w });
    cell.raw = null;
    r.raw = null;
  }
}

/** Merge the cells of row r over grid columns [c, c + n). */
export function mergeCells(m: TTable, r: number, c: number, n: number): void {
  const row = m.rows[r];
  if (!row || n < 2) throw new EditRefused("select two or more cells of one row");
  const st = starts(row);
  const a = st.indexOf(c), b = st.findIndex((s, k) => s + row.cells[k]!.span === c + n);
  if (a < 0 || b < a) throw new EditRefused("the selection does not cover whole cells");
  const parts = row.cells.slice(a, b + 1);
  let w = 0;
  for (let g = c; g < c + n; g++) w += gridWidth(m, g);
  const first = parts[0]!;
  const merged: TCell = { raw: null, open: first.open, tcPr: cellProps(first.tcPr, { span: n, w: w || undefined }), body: parts.map((p) => p.body).join(""), from: parts.flatMap((p) => p.from), span: n };
  row.cells.splice(a, parts.length, merged);
  row.raw = null;
}

/** Split the cell of row r starting at grid column c into one cell per grid column. */
export function splitCell(m: TTable, r: number, c: number): void {
  const row = m.rows[r];
  const st = row ? starts(row) : [];
  const k = st.indexOf(c);
  const cell = row?.cells[k];
  if (!row || !cell || cell.span < 2) throw new EditRefused("this cell is not merged");
  const out: TCell[] = [];
  for (let g = c; g < c + cell.span; g++) {
    const tcPr = cellProps(cell.tcPr, { span: 1, w: gridWidth(m, g) || undefined });
    out.push(g === c ? { ...cell, raw: null, tcPr, span: 1 } : fresh(cell, tcPr));
  }
  row.cells.splice(k, 1, ...out);
  row.raw = null;
}

/** A new table: borders on every edge, equal columns, one empty paragraph per cell. The harness checks this shape (docx-tables.ts). */
export function newTable(rows: number, columns: number, width: number): string {
  if (!(rows >= 1 && rows <= 100 && columns >= 1 && columns <= 63)) throw new EditRefused("a table has 1 to 100 rows and 1 to 63 columns");
  const w = Math.max(100, Math.floor(width / columns));
  const b = (n: string) => `<w:${n} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`;
  const tblPr = `<w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map(b).join("")}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr>`;
  const grid = `<w:tblGrid>${`<w:gridCol w:w="${w}"/>`.repeat(columns)}</w:tblGrid>`;
  const row = `<w:tr>${`<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr><w:p/></w:tc>`.repeat(columns)}</w:tr>`;
  return `<w:tbl>${tblPr}${grid}${row.repeat(rows)}</w:tbl>`;
}
