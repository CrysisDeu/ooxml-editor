/**
 * f3 table operations (docs/handover/f3.md): the DOCX editor declares each structural
 * change of a table as a key, in the order it made them, and this module replays them on
 * the original table and compares the result with the saved one.
 *
 *   tbl:<t>/<k>:trIns:<r>         row inserted at r: shaped like the row above it (r = 0: the row below)
 *   tbl:<t>/<k>:trDel:<r>         row r deleted
 *   tbl:<t>/<k>:colIns:<c>        grid column inserted at c; each row gains a cell there shaped like its
 *                                 neighbour (left; c = 0: right), and no cell may span across c
 *   tbl:<t>/<k>:colDel:<c>        grid column c deleted: a cell on it goes, a wider one loses one column
 *   tbl:<t>/<k>:w:<c>             grid column c's width, and the w:tcW of one-column cells on it, changed
 *   tbl:<t>/<k>:merge:<r>:<c>:<n> the cells of row r over columns c..c+n-1 are one cell (the first one's
 *                                 properties with w:gridSpan n), holding their content in order
 *   tbl:<t>/<k>:split:<r>:<c>     the cell of row r at column c is one cell per column, the first holding
 *                                 the content
 *   tbl:+<k>                      k new tables of the editor's shape (NEW_TABLE)
 *
 * t is the table's place among the original part's w:tbl. A new row, cell or column's
 * paragraphs are new paragraphs (p:+<k>) with the properties of the cell they copy. Every
 * cell the replay does not touch keeps its w:tcPr and content shape; the table's w:tblPr
 * never changes. Tables with w:vMerge, rows or tables holding other children, and nested
 * tables are not replayed (any declared operation on them FAILs).
 */
import type { XmlElementSpan, XmlIndex } from "@ooxml-editor/opc-patch";
import { align } from "./align.js";
import { insignificant } from "./ws.js";

export type TableOp =
  | { kind: "trIns" | "trDel"; r: number }
  | { kind: "colIns" | "colDel" | "w"; c: number }
  | { kind: "merge"; r: number; c: number; n: number }
  | { kind: "split"; r: number; c: number };

export interface TableKeys {
  added: number;
  logs: Map<number, TableOp[]>;
  bad: string[];
}

export function readTableKeys(changed: readonly string[]): TableKeys {
  const out: TableKeys = { added: 0, logs: new Map(), bad: [] };
  const seq = new Map<number, Map<number, TableOp>>();
  for (const k of changed) {
    const a = /^tbl:\+(\d+)$/.exec(k);
    if (a) {
      out.added += Number(a[1]);
      continue;
    }
    const m = /^tbl:(\d+)\/(\d+):(trIns|trDel|colIns|colDel|w|merge|split):(\d+(?::\d+)*)$/.exec(k);
    if (!m) continue;
    const t = Number(m[1]), n = Number(m[2]), args = m[4]!.split(":").map(Number);
    const kind = m[3]!;
    let op: TableOp | null = null;
    if ((kind === "trIns" || kind === "trDel") && args.length === 1) op = { kind, r: args[0]! };
    else if ((kind === "colIns" || kind === "colDel" || kind === "w") && args.length === 1) op = { kind, c: args[0]! };
    else if (kind === "merge" && args.length === 3) op = { kind, r: args[0]!, c: args[1]!, n: args[2]! };
    else if (kind === "split" && args.length === 2) op = { kind, r: args[0]!, c: args[1]! };
    if (!op) out.bad.push(k);
    else seq.set(t, (seq.get(t) ?? new Map()).set(n, op));
  }
  for (const [t, ops] of seq) {
    const ks = [...ops.keys()].sort((x, y) => x - y);
    if (ks.some((k, i) => k !== i + 1)) out.bad.push(`tbl:${t}: operations not numbered 1..${ks.length}`);
    out.logs.set(t, ks.map((k) => ops.get(k)!));
  }
  return out;
}

interface Cell {
  tcPr: string;
  /** The cell with its paragraphs (and nested tables) cut out: its content's shape. */
  shape: string;
  span: number;
  /** A cell the replay made: its paragraphs are new and take the properties of `pool`'s paragraphs. */
  fresh: boolean;
  /** Original w:tc whose paragraphs a fresh cell copies (null: a new table's cell, no properties). */
  pool: XmlElementSpan | null;
  /** Its w:tcW may hold any width. */
  anyWidth: boolean;
  el?: XmlElementSpan;
}
interface Row {
  shell: string;
  cells: Cell[];
}
interface Model {
  /** Original cells the operations deleted (their paragraphs must be declared gone). */
  gone?: XmlElementSpan[];
  tblPr: string;
  cols: string[];
  rows: Row[];
}

const strip = (x: string) => insignificant(x.replace(/\s+[\w.-]+:(paraId|textId)="[^"]*"/g, ""));
const leaf = (idx: XmlIndex, root: XmlElementSpan) => idx.elements.filter((e) => (e.name === "w:p" || e.name === "w:tbl") && e.start > root.start && e.end < root.end);
function cut(idx: XmlIndex, root: XmlElementSpan, spans: XmlElementSpan[]): string {
  let out = "", at = root.start;
  for (const p of spans.sort((a, b) => a.start - b.start || b.end - a.end)) {
    if (p.start < at) continue;
    out += idx.text.slice(at, p.start) + "\u0001";
    at = p.end;
  }
  return (out + idx.text.slice(at, root.end)).replace(/\u0001+/g, "\u0001");
}
const spanOf = (tcPr: string) => Math.max(1, Number(/<w:gridSpan w:val="(\d+)"/.exec(tcPr)?.[1] ?? 1) || 1);
/** A w:tcPr compared without its w:gridSpan (the span is compared as a number), its w:vMerge, and (anyWidth) its w:tcW width. */
const normPr = (tcPr: string, anyWidth: boolean) => {
  let s = tcPr.replace(/<w:gridSpan\b[^>]*\/>/g, "").replace(/<w:vMerge\b[^>]*\/>/g, "");
  if (anyWidth) s = s.replace(/<w:tcW\b[^>]*\/>/g, "<w:tcW/>");
  return strip(s.replace(/^<w:tcPr><\/w:tcPr>$|^<w:tcPr\/>$/, ""));
};

/** The table as rows of cells; null with the reason when it cannot be replayed. */
export function readModel(idx: XmlIndex, tbl: XmlElementSpan): Model | string {
  const t = idx.text;
  if (idx.elements.some((e) => e.name === "w:vMerge" && e.start > tbl.start && e.end < tbl.end)) return "it has vertically merged cells";
  if (idx.elements.some((e) => e.name === "w:tbl" && e.start > tbl.start && e.end < tbl.end)) return "it holds a nested table";
  const kids = idx.children(tbl);
  if (kids.some((k) => !/^w:(tblPr|tblGrid|tr)$/.test(k.name))) return "it holds other elements between its rows";
  const grid = kids.find((k) => k.name === "w:tblGrid");
  const cols = grid ? idx.children(grid).map((k) => strip(t.slice(k.start, k.end))) : [];
  if (grid && idx.children(grid).some((k) => k.name !== "w:gridCol")) return "its grid holds other elements";
  const tblPr = kids.find((k) => k.name === "w:tblPr");
  const rows: Row[] = [];
  for (const tr of kids.filter((k) => k.name === "w:tr")) {
    const rk = idx.children(tr);
    if (rk.some((k) => !/^w:(tblPrEx|trPr|tc)$/.test(k.name))) return "a row holds other elements";
    const tcs = rk.filter((k) => k.name === "w:tc");
    const shell = strip(t.slice(tr.start, tr.selfClosing ? tr.end : tr.contentStart) + rk.filter((k) => k.name !== "w:tc").map((k) => t.slice(k.start, k.end)).join(""));
    rows.push({
      shell,
      cells: tcs.map((tc) => {
        const p = idx.children(tc).find((k) => k.name === "w:tcPr");
        const tcPr = p ? t.slice(p.start, p.end) : "";
        const shape = strip(cut(idx, tc, leaf(idx, tc)).replace(tcPr, ""));
        return { tcPr, shape, span: spanOf(tcPr), fresh: false, pool: null, anyWidth: false, el: tc };
      }),
    });
  }
  return { tblPr: tblPr ? strip(t.slice(tblPr.start, tblPr.end)) : "", cols, rows };
}

const starts = (r: Row) => r.cells.reduce<number[]>((a, c, k) => (a.push(k ? a[k - 1]! + r.cells[k - 1]!.span : 0), a), []);
const freshLike = (c: Cell, span = 1): Cell => ({ tcPr: c.tcPr, shape: "<w:tc>\u0001</w:tc>", span, fresh: true, pool: c.fresh ? c.pool : (c.el ?? null), anyWidth: true });

/** Replay the operations on the original model. Returns the expected model or the first problem. */
export function replay(m: Model, ops: TableOp[]): Model | string {
  const x: Model = { gone: [], tblPr: m.tblPr, cols: [...m.cols], rows: m.rows.map((r) => ({ shell: r.shell, cells: [...r.cells] })) };
  for (const [n, op] of ops.entries()) {
    const at = `operation ${n + 1} (${op.kind})`;
    if (op.kind === "trIns") {
      const src = x.rows[op.r > 0 ? op.r - 1 : 0];
      if (!src || op.r > x.rows.length) return `${at}: no row ${op.r}`;
      x.rows.splice(op.r, 0, { shell: src.shell, cells: src.cells.map((c) => ({ ...freshLike(c, c.span), anyWidth: c.anyWidth })) });
    } else if (op.kind === "trDel") {
      if (!x.rows[op.r] || x.rows.length < 2) return `${at}: no row ${op.r} to delete`;
      for (const c of x.rows.splice(op.r, 1)[0]!.cells) if (!c.fresh && c.el) x.gone!.push(c.el);
    } else if (op.kind === "colIns") {
      if (op.c > x.cols.length) return `${at}: no column ${op.c}`;
      x.cols.splice(op.c, 0, x.cols[Math.max(0, op.c - 1)] ?? "");
      for (const r of x.rows) {
        const st = starts(r);
        if (st.some((s, k) => s < op.c && op.c < s + r.cells[k]!.span)) return `${at}: a cell spans across column ${op.c}`;
        let k = st.indexOf(op.c);
        if (k < 0) k = r.cells.length;
        const nb = r.cells[op.c > 0 ? k - 1 : k] ?? r.cells[0]!;
        r.cells.splice(k, 0, freshLike(nb));
      }
      // The new column's width is a copy of its neighbour's.
    } else if (op.kind === "colDel") {
      if (op.c >= x.cols.length || x.cols.length < 2) return `${at}: no column ${op.c} to delete`;
      x.cols.splice(op.c, 1);
      for (const r of x.rows) {
        const st = starts(r);
        const k = st.findIndex((s, i) => s <= op.c && op.c < s + r.cells[i]!.span);
        if (k < 0) continue;
        const c = r.cells[k]!;
        if (c.span > 1) r.cells[k] = { ...c, span: c.span - 1 };
        else for (const g of r.cells.splice(k, 1)) if (!g.fresh && g.el) x.gone!.push(g.el);
      }
    } else if (op.kind === "w") {
      if (op.c >= x.cols.length) return `${at}: no column ${op.c}`;
      x.cols[op.c] = "*";
      for (const r of x.rows) {
        const st = starts(r);
        const k = st.indexOf(op.c);
        if (k >= 0 && r.cells[k]!.span === 1) r.cells[k] = { ...r.cells[k]!, anyWidth: true };
      }
    } else if (op.kind === "merge") {
      const r = x.rows[op.r];
      if (!r || op.n < 2) return `${at}: no row ${op.r}`;
      const st = starts(r);
      const a = st.indexOf(op.c), b = st.findIndex((s, k) => s + r.cells[k]!.span === op.c + op.n);
      if (a < 0 || b < a) return `${at}: columns ${op.c}+${op.n} do not cover whole cells`;
      const parts = r.cells.slice(a, b + 1);
      const inner = (x: string) => x.replace(/^<w:tc\b[^>]*>/, "").replace(/<\/w:tc>$/, "");
      const open = /^<w:tc\b[^>]*>/.exec(parts[0]!.shape)?.[0] ?? "<w:tc>";
      const shape = (open + parts.map((p) => inner(p.shape)).join("") + "</w:tc>").replace(/\u0001+/g, "\u0001");
      r.cells.splice(a, parts.length, { ...parts[0]!, shape, span: op.n, anyWidth: true });
    } else if (op.kind === "split") {
      const r = x.rows[op.r];
      const st = r ? starts(r) : [];
      const k = st.indexOf(op.c);
      const c = r?.cells[k];
      if (!r || !c || c.span < 2) return `${at}: no merged cell at row ${op.r} column ${op.c}`;
      const out: Cell[] = [{ ...c, span: 1, anyWidth: true }];
      for (let g = 1; g < c.span; g++) out.push(freshLike(c));
      r.cells.splice(k, 1, ...out);
    }
  }
  return x;
}

/** Compare the saved table with the expected one. Returns problems, and the saved cells that are fresh with their pool. */
export function compareModel(exp: Model, saved: Model, label: string): { problems: string[]; fresh: Map<XmlElementSpan, XmlElementSpan | null> } {
  const problems: string[] = [];
  const fresh = new Map<XmlElementSpan, XmlElementSpan | null>();
  if (exp.tblPr !== saved.tblPr) problems.push(`${label}: its w:tblPr changed`);
  if (exp.cols.length !== saved.cols.length) problems.push(`${label}: ${saved.cols.length} grid columns, the operations give ${exp.cols.length}`);
  else exp.cols.forEach((c, k) => {
    const ok = c === "*" ? /^<w:gridCol w:w="\d+"\/>$/.test(saved.cols[k]!) : c === saved.cols[k];
    if (!ok) problems.push(`${label}: grid column ${k} changed`);
  });
  if (exp.rows.length !== saved.rows.length) {
    problems.push(`${label}: ${saved.rows.length} rows, the operations give ${exp.rows.length}`);
    return { problems, fresh };
  }
  exp.rows.forEach((er, ri) => {
    const sr = saved.rows[ri]!;
    if (er.shell !== sr.shell) problems.push(`${label}: row ${ri}'s own properties changed`);
    if (er.cells.length !== sr.cells.length) return void problems.push(`${label}: row ${ri} has ${sr.cells.length} cells, the operations give ${er.cells.length}`);
    er.cells.forEach((ec, ci) => {
      const sc = sr.cells[ci]!;
      if (ec.span !== sc.span) problems.push(`${label}: cell ${ri}:${ci} spans ${sc.span} columns, the operations give ${ec.span}`);
      if (normPr(ec.tcPr, ec.anyWidth) !== normPr(sc.tcPr, ec.anyWidth)) problems.push(`${label}: cell ${ri}:${ci}'s w:tcPr is not the one the operations give`);
      if (ec.fresh) {
        // A new cell holds paragraphs only (typed into or not).
        if (!/^<w:tc\b[^>]*>\u0001<\/w:tc>$/.test(sc.shape)) problems.push(`${label}: new cell ${ri}:${ci} holds more than paragraphs`);
        fresh.set(sc.el!, ec.pool);
      } else if (ec.shape !== sc.shape) problems.push(`${label}: cell ${ri}:${ci}'s content changed shape`);
    });
  });
  return { problems, fresh };
}

/** The shape of a table the editor adds (docx-editor/src/table.ts newTable): every cell fresh, with no properties to copy. */
export function newTableProblems(m: Model | string, label: string): { problems: string[]; fresh: Map<XmlElementSpan, XmlElementSpan | null> } {
  const fresh = new Map<XmlElementSpan, XmlElementSpan | null>();
  if (typeof m === "string") return { problems: [`${label}: ${m}`], fresh };
  const problems: string[] = [];
  const b = (n: string) => `<w:${n} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`;
  const want = `<w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map(b).join("")}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr>`;
  if (m.tblPr !== want) problems.push(`${label}: not the editor's new-table properties`);
  if (!m.cols.length || m.cols.some((c) => !/^<w:gridCol w:w="\d+"\/>$/.test(c))) problems.push(`${label}: its grid is not plain columns`);
  for (const [ri, r] of m.rows.entries()) {
    if (r.shell !== "<w:tr>") problems.push(`${label}: row ${ri} has properties`);
    for (const [ci, c] of r.cells.entries()) {
      if (!/^<w:tcPr><w:tcW w:w="\d+" w:type="dxa"\/><\/w:tcPr>$/.test(c.tcPr) || c.shape !== "<w:tc>\u0001</w:tc>") problems.push(`${label}: cell ${ri}:${ci} is not a plain new cell`);
      fresh.set(c.el!, null);
    }
    if (r.cells.reduce((n, c) => n + c.span, 0) !== m.cols.length) problems.push(`${label}: row ${ri} does not fill the grid`);
  }
  if (!m.rows.length) problems.push(`${label}: no rows`);
  return { problems: problems.slice(0, 3), fresh };
}

export interface TablePlan {
  problems: string[];
  /** Tables cut out of the outside comparison: original ones and saved ones. */
  cutO: Set<XmlElementSpan>;
  cutS: Set<XmlElementSpan>;
  /** Saved paragraphs of fresh cells -> original paragraphs whose properties they take ([]: none, a new table). */
  pool: Map<XmlElementSpan, XmlElementSpan[]>;
  /** Original paragraphs of the cells the operations deleted. */
  gone: XmlElementSpan[];
}

/**
 * Pair the declared tables of the element (by their position among the part's tables)
 * with the saved ones, find the new ones, replay and compare. `allT`: the original
 * part's w:tbl in document order.
 */
export function planTables(oi: XmlIndex, oe: XmlElementSpan, si: XmlIndex, se: XmlElementSpan, keys: TableKeys): TablePlan {
  const plan: TablePlan = { problems: [...keys.bad.map((b) => `bad table key ${b}`)], cutO: new Set(), cutS: new Set(), pool: new Map(), gone: [] };
  if (!keys.added && !keys.logs.size) return plan;
  const allT = oi.elements.filter((e) => e.name === "w:tbl");
  const top = (idx: XmlIndex, root: XmlElementSpan) => idx.elements.filter((e) => e.name === "w:tbl" && e.start > root.start && e.end < root.end && !idx.elements.some((x) => x.name === "w:tbl" && x !== e && x.start < e.start && e.end < x.end && x.start > root.start));
  const ot = top(oi, oe), st = top(si, se);
  const shellOf = (idx: XmlIndex, t: XmlElementSpan) => strip(cut(idx, t, leaf(idx, t).filter((p) => p.name === "w:p")));
  const declared = new Set([...keys.logs.keys()].map((t) => allT[t]).filter((x): x is XmlElementSpan => !!x));
  for (const t of keys.logs.keys()) if (!allT[t] || !ot.includes(allT[t]!)) plan.problems.push(`tbl:${t}: no such table at the top of the declared element`);
  const { hunks } = align(ot.map((t, i) => (declared.has(t) ? `\u0002${i}` : shellOf(oi, t))), st.map((t) => shellOf(si, t)));
  let newLeft = keys.added;
  const fresh = new Map<XmlElementSpan, XmlElementSpan | null>();
  for (const h of hunks) {
    const undeclared = h.o.filter((i) => !declared.has(ot[i]!));
    if (undeclared.length) {
      plan.problems.push(`table ${allT.indexOf(ot[undeclared[0]!]!)} changed shape without a table key`);
      continue;
    }
    const extra = h.s.length - h.o.length;
    if (extra < 0 || extra > newLeft) {
      plan.problems.push(`${h.s.length - h.o.length} tables added or removed, declared tbl:+${keys.added}`);
      continue;
    }
    // Which saved tables of the hunk are the new ones: those of the editor's shape, tried in order.
    const isNew = h.s.map((j) => !newTableProblems(readModel(si, st[j]!), "").problems.length);
    const pick: number[] = [];
    for (let k = 0; k < h.s.length && pick.length < extra; k++) if (isNew[k]) pick.push(k);
    if (pick.length < extra) {
      plan.problems.push(`a new table is not of the editor's shape`);
      continue;
    }
    newLeft -= extra;
    let oi2 = 0;
    h.s.forEach((j, k) => {
      const s = st[j]!;
      plan.cutS.add(s);
      if (pick.includes(k)) {
        const r = newTableProblems(readModel(si, s), `new table`);
        plan.problems.push(...r.problems);
        for (const [a, b] of r.fresh) fresh.set(a, b);
        return;
      }
      const o = ot[h.o[oi2++]!]!;
      plan.cutO.add(o);
      const t = allT.indexOf(o);
      const label = `tbl:${t}`;
      const om = readModel(oi, o), sm = readModel(si, s);
      if (typeof om === "string") return void plan.problems.push(`${label}: not replayed: ${om}`);
      if (typeof sm === "string") return void plan.problems.push(`${label}: the saved table cannot be read: ${sm}`);
      const exp = replay(om, keys.logs.get(t) ?? []);
      if (typeof exp === "string") return void plan.problems.push(`${label}: ${exp}`);
      for (const tc of exp.gone ?? []) plan.gone.push(...oi.elements.filter((e) => e.name === "w:p" && e.start > tc.start && e.end < tc.end));
      const r = compareModel(exp, sm, label);
      plan.problems.push(...r.problems.slice(0, 3));
      for (const [a, b] of r.fresh) fresh.set(a, b);
    });
  }
  if (newLeft) plan.problems.push(`tbl:+${keys.added} declared, ${keys.added - newLeft} new tables found`);
  for (const [tc, pool] of fresh) {
    const ps = si.elements.filter((e) => e.name === "w:p" && e.start > tc.start && e.end < tc.end);
    const src = pool ? oi.elements.filter((e) => e.name === "w:p" && e.start > pool.start && e.end < pool.end) : [];
    for (const p of ps) plan.pool.set(p, src);
  }
  return plan;
}
