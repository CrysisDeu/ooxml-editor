/**
 * L11 rules for a declared SpreadsheetML worksheet that keys alone cannot state
 * (review 4):
 * - `shift:<row|col>:<at>:<n>` (a row/column insert, n > 0, or delete, n < 0):
 *   every cell and row the op moves is its source with a new address: same
 *   style, type and value (a formula cell: same style; its formula and cached
 *   value may follow the shift). Declaring the moved cells' keys does not free
 *   them (finding 1).
 * - rows in ascending r, cells of a row in ascending column, where the
 *   original was in order (finding 7).
 * - every shared-formula follower (<f t="shared" si="k"/>) has its master
 *   (<f t="shared" si="k" ref=...>text</f>) in the part, where the original did (finding 9).
 */
import type { XmlElementSpan, XmlIndex } from "@ooxml-editor/opc-patch";
import { insignificant } from "./ws.js";

const colNum = (s: string) => [...s].reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
const colName = (n: number) => {
  let s = "";
  for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
};
const parseRef = (r: string) => {
  const m = /^([A-Z]+)(\d+)$/.exec(r);
  return m ? { col: colNum(m[1]!), row: Number(m[2]) } : null;
};


const local = (n: string) => n.slice(n.indexOf(":") + 1);
/** Worksheet children a row/column op moves by their range only. */
const RANGED = new Set(["conditionalFormatting", "dataValidation", "hyperlink", "mergeCell", "protectedRange", "ignoredError"]);
const cellsOf = (idx: XmlIndex, root: XmlElementSpan) => idx.elements.filter((e) => local(e.name) === "c" && e.start >= root.start && e.end <= root.end && local(idx.elements[e.parent]?.name ?? "") === "row");
const rowsOf = (idx: XmlIndex, root: XmlElementSpan) => idx.elements.filter((e) => local(e.name) === "row" && e.start >= root.start && e.end <= root.end);
const startTag = (idx: XmlIndex, e: XmlElementSpan) => idx.text.slice(e.start, e.selfClosing ? e.end : e.contentStart);

/** A moved cell without what the move may change: its r, and for a formula cell its formula, cached value and type. */
function movedCell(idx: XmlIndex, c: XmlElementSpan): string {
  const t = idx.text.slice(c.start, c.end);
  const hasF = idx.children(c).some((k) => local(k.name) === "f");
  let out = t.replace(/^(<[^>]*?)\s+r="[^"]*"/, "$1");
  if (hasF) out = out.replace(/^(<[^>]*?)\s+t="[^"]*"/, "$1").replace(/<(\w+:)?f\b[^>]*\/>|<(\w+:)?f\b[^>]*>[\s\S]*?<\/(\w+:)?f>/g, "").replace(/<(\w+:)?v\b[^>]*>[\s\S]*?<\/(\w+:)?v>|<(\w+:)?v\b[^>]*\/>/g, ""); // the cached value with its attributes (xml:space: review 10, finding 10)
  return insignificant(out.replace(/^<([\w:.-]+)([^>]*?)\s*\/>$/, "<$1$2></$1>"));
}

export function checkSheet(oi: XmlIndex, oe: XmlElementSpan, si: XmlIndex, se: XmlElementSpan, keys: readonly string[]): string[] {
  const problems: string[] = [];
  // Shift: moved cells and rows are their sources.
  for (const k of keys) {
    const m = /^shift:(row|col):(\d+):(-?\d+)$/.exec(k);
    if (!m) continue;
    const axis = m[1]!, at = Number(m[2]), n = Number(m[3]);
    const move = (i: number): number | null => (i < at ? i : n > 0 ? i + n : i < at - n ? null : i + n);
    const saved = new Map(cellsOf(si, se).map((c) => [c.attributes.r ?? "", c]));
    let bad = 0;
    const examples: string[] = [];
    for (const c of cellsOf(oi, oe)) {
      const p = parseRef(c.attributes.r ?? "");
      if (!p) continue;
      const to = move(axis === "row" ? p.row : p.col);
      if (to === null || to === (axis === "row" ? p.row : p.col)) continue;
      const ref = axis === "row" ? `${colName(p.col)}${to}` : `${colName(to)}${p.row}`;
      const sc = saved.get(ref);
      if (!sc || movedCell(si, sc) !== movedCell(oi, c)) {
        bad++;
        if (examples.length < 3) examples.push(`${c.attributes.r}->${ref}${sc ? "" : " (missing)"}`);
      }
    }
    if (axis === "row") {
      const savedRows = new Map(rowsOf(si, se).map((r) => [r.attributes.r ?? "", r]));
      const strip = (x: string) => x.replace(/\s+r="[^"]*"/, "").replace(/\s*\/?>$/, "");
      for (const r of rowsOf(oi, oe)) {
        if (r.attributes.r === undefined) continue; // shortcut: a row with no r is not followed; its cells are (by their keys)
        const to = move(Number(r.attributes.r));
        if (to === null || to === Number(r.attributes.r)) continue;
        // An empty row pushed past the last row (1048576) is dropped, as Excel does.
        if (to > 1048576 && !oi.children(r).length) continue;
        const sr = savedRows.get(String(to));
        if (!sr || strip(startTag(si, sr)) !== strip(startTag(oi, r))) {
          bad++;
          if (examples.length < 3) examples.push(`row ${r.attributes.r}->${to}`);
        }
      }
    }
    if (bad) problems.push(`${k}: ${bad} moved cells or rows are not their source at the new address, e.g. ${examples.join(" ")}`);
    // Review 5, finding 4. Inserted rows and columns are empty.
    if (n > 0) {
      const extra = cellsOf(si, se).filter((c) => {
        const q = parseRef(c.attributes.r ?? "");
        const i = q ? (axis === "row" ? q.row : q.col) : 0;
        return i >= at && i < at + n;
      });
      if (extra.length) problems.push(`${k}: ${extra.length} cells in the inserted ${axis === "row" ? "rows" : "columns"}, e.g. ${extra[0]!.attributes.r}`);
    }
    // A column op changes a row's start tag only in its spans.
    if (axis === "col") {
      const savedRows = new Map(rowsOf(si, se).map((r) => [r.attributes.r ?? "", r]));
      const strip = (x: string) => x.replace(/\s+spans="[^"]*"/, "").replace(/\s*\/?>$/, "");
      const changed = rowsOf(oi, oe).filter((r) => {
        const sr = savedRows.get(r.attributes.r ?? "");
        return sr && strip(startTag(si, sr)) !== strip(startTag(oi, r));
      });
      if (changed.length) problems.push(`${k}: ${changed.length} rows changed beyond their spans, e.g. row ${changed[0]!.attributes.r}`);
    }
    // Ranges the op moves (conditional formats, validations, hyperlinks, merges, ...)
    // change only their range: each saved one, range and formulas aside, is an original one.
    const ranged = (idx: XmlIndex, root: XmlElementSpan) =>
      idx.elements
        .filter((e) => RANGED.has(local(e.name)) && e.start >= root.start && e.end <= root.end)
        .map((e) => idx.text.slice(e.start, e.end).replace(/\s+(sqref|ref)="[^"]*"/g, "").replace(/<((\w+:)?(formula\d?|f|sqref))>[\s\S]*?<\/\1>/g, "<$1/>"));
    const pool = ranged(oi, oe);
    const odd = ranged(si, se).filter((x) => {
      const i = pool.indexOf(x);
      if (i < 0) return true;
      pool.splice(i, 1);
      return false;
    });
    if (odd.length) problems.push(`${k}: ${odd.length} moved ranges changed beyond their range, e.g. ${odd[0]!.slice(0, 80)}`);
    // The dimension covers what is left.
    const dim = (idx: XmlIndex, root: XmlElementSpan) => idx.elements.find((e) => local(e.name) === "dimension" && e.start >= root.start && e.end <= root.end)?.attributes.ref;
    const span = (idx: XmlIndex, root: XmlElementSpan) => {
      const refs = cellsOf(idx, root).map((c) => parseRef(c.attributes.r ?? "")).filter((x): x is { col: number; row: number } => !!x);
      if (!refs.length) return null;
      const r = (a: number[]) => [a.reduce((x, y) => (y < x ? y : x)), a.reduce((x, y) => (y > x ? y : x))]; // not Math.min(...a): POI bug62181 has 100 000 cells
      const [c1, c2] = r(refs.map((x) => x.col)), [r1, r2] = r(refs.map((x) => x.row));
      return c1 === c2 && r1 === r2 ? `${colName(c1!)}${r1}` : `${colName(c1!)}${r1}:${colName(c2!)}${r2}`;
    };
    const od = dim(oi, oe), sd = dim(si, se);
    // An emptied sheet keeps whatever dimension (Excel writes A1); only a sheet with cells is held to it.
    const now = span(si, se);
    if (od !== undefined && od === span(oi, oe) && now !== null && sd !== now) problems.push(`${k}: dimension ${sd} is not the range of the cells (${now}), as it was before the move`);
  }
  // Order of rows and cells.
  const ordered = (idx: XmlIndex, root: XmlElementSpan) => {
    const rows = rowsOf(idx, root).map((r) => Number(r.attributes.r));
    if (rows.some((r, i) => i > 0 && !(r > rows[i - 1]!))) return "rows";
    for (const r of rowsOf(idx, root)) {
      const cols = idx.children(r).filter((c) => local(c.name) === "c" && c.attributes.r).map((c) => parseRef(c.attributes.r!)?.col ?? 0);
      if (cols.some((c, i) => i > 0 && !(c > cols[i - 1]!))) return `cells of row ${r.attributes.r}`;
    }
    return null;
  };
  const so = ordered(si, se);
  if (so && !ordered(oi, oe)) problems.push(`${so} out of order`);
  // Shared formulas: each si has one master, and its followers lie in its ref range (review 5, finding 7).
  const sharedIssues = (idx: XmlIndex, root: XmlElementSpan) => {
    const fs = idx.elements.filter((e) => local(e.name) === "f" && e.attributes.t === "shared" && e.start >= root.start && e.end <= root.end);
    const masters = new Map<string, XmlElementSpan[]>();
    for (const f of fs) if (f.attributes.ref !== undefined && !f.selfClosing && f.contentEnd > f.contentStart) masters.set(f.attributes.si ?? "", [...(masters.get(f.attributes.si ?? "") ?? []), f]);
    const out = new Set<string>();
    for (const f of fs) {
      const si = f.attributes.si ?? "";
      const m = masters.get(si);
      if (!m) {
        out.add(`si=${si} has no master`);
        continue;
      }
      if (m.length > 1) out.add(`si=${si} has ${m.length} masters`);
      const cell = idx.elements[f.parent];
      const at = parseRef(cell?.attributes.r ?? "");
      const [a, b] = (m[0]!.attributes.ref ?? "").split(":").map(parseRef);
      if (at && a && !(at.row >= a.row && at.row <= (b ?? a).row && at.col >= a.col && at.col <= (b ?? a).col)) out.add(`si=${si}: ${cell!.attributes.r} lies outside its master's range ${m[0]!.attributes.ref}`);
    }
    return out;
  };
  const before = sharedIssues(oi, oe);
  const after = [...sharedIssues(si, se)].filter((x) => !before.has(x));
  if (after.length) problems.push(`shared formula ${after.slice(0, 3).join("; ")}`);
  return problems;
}
