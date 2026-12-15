/**
 * Moving cell references when rows or columns are inserted or deleted, the way
 * Excel does it, and translating a formula by an offset (shared formulas).
 *
 * The scanner understands what a stored (file-syntax) formula can contain:
 * strings, quoted and unquoted sheet prefixes, external-workbook prefixes [n],
 * 3-D references Sheet1:Sheet3!, structured references Table[...], errors #REF!,
 * function names, cell refs, ranges, whole-column (A:C) and whole-row (2:5) ranges.
 * Anything it cannot place is reported so the caller refuses the operation.
 */
import { colName } from "./a1.js";

export const MAX_ROW = 1048576;
export const MAX_COL = 16384;

/** Insert `count` rows/columns before index `at`, or delete `at` .. `at+count-1`. 1-based. */
export interface StructOp {
  axis: "row" | "col";
  sheet: string;
  at: number;
  count: number;
  delete: boolean;
}

export class CannotMove extends Error {
  constructor(message: string) {
    super(message);
    this.name = "CannotMove";
  }
}

interface Coord {
  n: number;
  abs: boolean;
}

/** Shift one coordinate (a row or a column number) for a single-cell reference. null = deleted. */
export function shiftIndex(i: number, op: StructOp): number | null {
  if (!op.delete) return i >= op.at ? i + op.count : i;
  const last = op.at + op.count - 1;
  if (i < op.at) return i;
  if (i > last) return i - op.count;
  return null;
}

/** Shift a span lo..hi on the op's axis. null = the whole span was deleted. */
export function shiftSpan(lo: number, hi: number, op: StructOp): [number, number] | null {
  if (!op.delete) return [lo >= op.at ? lo + op.count : lo, hi >= op.at ? hi + op.count : hi];
  const last = op.at + op.count - 1;
  if (lo >= op.at && hi <= last) return null;
  const nlo = lo > last ? lo - op.count : lo >= op.at ? op.at : lo;
  const nhi = hi > last ? hi - op.count : hi >= op.at ? op.at - 1 : hi;
  return [nlo, nhi];
}

const limit = (op: StructOp) => (op.axis === "row" ? MAX_ROW : MAX_COL);

function colNum(s: string): number {
  let c = 0;
  for (const ch of s.toUpperCase()) c = c * 26 + (ch.charCodeAt(0) - 64);
  return c;
}

const CELL = /^(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})$/;
const COL = /^(\$?)([A-Za-z]{1,3})$/;
const ROW = /^(\$?)(\d{1,7})$/;

type Ref =
  | { kind: "cell"; col: Coord; row: Coord }
  | { kind: "cols"; a: Coord; b: Coord }
  | { kind: "rows"; a: Coord; b: Coord }
  | { kind: "area"; c1: Coord; r1: Coord; c2: Coord; r2: Coord };

const fmtCol = (c: Coord) => `${c.abs ? "$" : ""}${colName(c.n)}`;
const fmtRow = (r: Coord) => `${r.abs ? "$" : ""}${r.n}`;
function fmtRef(r: Ref): string {
  switch (r.kind) {
    case "cell":
      return fmtCol(r.col) + fmtRow(r.row);
    case "cols":
      return `${fmtCol(r.a)}:${fmtCol(r.b)}`;
    case "rows":
      return `${fmtRow(r.a)}:${fmtRow(r.b)}`;
    case "area":
      return `${fmtCol(r.c1)}${fmtRow(r.r1)}:${fmtCol(r.c2)}${fmtRow(r.r2)}`;
  }
}

function parseCell(s: string): { col: Coord; row: Coord } | null {
  const m = CELL.exec(s);
  if (!m) return null;
  const col = colNum(m[2]!);
  const row = Number(m[4]);
  if (col < 1 || col > MAX_COL || row < 1 || row > MAX_ROW) return null;
  return { col: { n: col, abs: m[1] === "$" }, row: { n: row, abs: m[3] === "$" } };
}

/** Apply a structural op to a parsed ref on the op's sheet. null = #REF!. */
function moveRef(r: Ref, op: StructOp): Ref | null {
  const lim = limit(op);
  const span = (a: Coord, b: Coord): [Coord, Coord] | null => {
    const lo = Math.min(a.n, b.n), hi = Math.max(a.n, b.n);
    const s = shiftSpan(lo, hi, op);
    if (!s) return null;
    if (s[1] > lim) throw new CannotMove(`a reference would move past the last ${op.axis === "row" ? "row" : "column"}`);
    const [first, second] = a.n <= b.n ? [a, b] : [b, a];
    return [{ n: s[0], abs: first.abs }, { n: s[1], abs: second.abs }];
  };
  switch (r.kind) {
    case "cell": {
      const c = op.axis === "row" ? r.row : r.col;
      const n = shiftIndex(c.n, op);
      if (n === null) return null;
      if (n > lim) throw new CannotMove(`a reference would move past the last ${op.axis === "row" ? "row" : "column"}`);
      return op.axis === "row" ? { ...r, row: { n, abs: c.abs } } : { ...r, col: { n, abs: c.abs } };
    }
    case "rows": {
      if (op.axis !== "row") return r;
      const s = span(r.a, r.b);
      return s ? { kind: "rows", a: s[0], b: s[1] } : null;
    }
    case "cols": {
      if (op.axis !== "col") return r;
      const s = span(r.a, r.b);
      return s ? { kind: "cols", a: s[0], b: s[1] } : null;
    }
    case "area": {
      if (op.axis === "row") {
        const s = span(r.r1, r.r2);
        return s ? { ...r, r1: s[0], r2: s[1] } : null;
      }
      const s = span(r.c1, r.c2);
      return s ? { ...r, c1: s[0], c2: s[1] } : null;
    }
  }
}

/** Copy semantics: move relative parts by (dr, dc). null = off the sheet (#REF!). */
function translateRef(r: Ref, dr: number, dc: number): Ref | null {
  const mv = (c: Coord, d: number, lim: number): Coord | null => {
    if (c.abs || d === 0) return c;
    const n = c.n + d;
    return n < 1 || n > lim ? null : { n, abs: false };
  };
  switch (r.kind) {
    case "cell": {
      const col = mv(r.col, dc, MAX_COL), row = mv(r.row, dr, MAX_ROW);
      return col && row ? { kind: "cell", col, row } : null;
    }
    case "cols": {
      const a = mv(r.a, dc, MAX_COL), b = mv(r.b, dc, MAX_COL);
      return a && b ? { kind: "cols", a, b } : null;
    }
    case "rows": {
      const a = mv(r.a, dr, MAX_ROW), b = mv(r.b, dr, MAX_ROW);
      return a && b ? { kind: "rows", a, b } : null;
    }
    case "area": {
      const c1 = mv(r.c1, dc, MAX_COL), r1 = mv(r.r1, dr, MAX_ROW), c2 = mv(r.c2, dc, MAX_COL), r2 = mv(r.r2, dr, MAX_ROW);
      return c1 && r1 && c2 && r2 ? { kind: "area", c1, r1, c2, r2 } : null;
    }
  }
}

interface Piece {
  start: number;
  end: number;
  /** Sheet the reference points at; null = the formula's own sheet. */
  sheet: string | null;
  /** Text of the sheet prefix including "!", kept as written. */
  prefix: string;
  ref: Ref;
}

export interface ScanResult {
  pieces: Piece[];
  /** 3-D references, as [first sheet, last sheet]. */
  threeD: [string, string][];
  external: boolean;
  structured: boolean;
}

// Any character outside ASCII but a space is a name character too, as in Excel: POI's
// unicodeSheetName.xlsx writes Sheet・1!$A$1 unquoted (U+30FB, punctuation; a18 sweep).
const IDENT = /[\p{L}\p{N}_.$\\]|[^\x00-\x7f\p{Z}]/u;

function unquoteSheet(q: string): string {
  return q.slice(1, -1).replace(/''/g, "'");
}

/** Find every reference in a formula. */
export function scanFormula(f: string): ScanResult {
  const pieces: Piece[] = [];
  const threeD: [string, string][] = [];
  let external = false;
  let structured = false;
  let i = 0;
  const n = f.length;

  // Read one reference body (no prefix) at i; returns [end, ref] or null.
  const readBody = (at: number): [number, Ref] | null => {
    let j = at;
    while (j < n && IDENT.test(f[j]!)) j++;
    const t1 = f.slice(at, j);
    if (!t1 || f[j] === "(") return null;
    const c1 = parseCell(t1);
    const tryRange = (): [number, string] | null => {
      if (f[j] !== ":") return null;
      let k = j + 1;
      // A sheet prefix on the second half (Sheet1!A1:Sheet1!B2) is rare; not accepted.
      while (k < n && IDENT.test(f[k]!)) k++;
      if (f[k] === "!" || f[k] === "(") return null;
      return [k, f.slice(j + 1, k)];
    };
    if (c1) {
      const rg = tryRange();
      if (rg) {
        const c2 = parseCell(rg[1]);
        if (c2) return [rg[0], { kind: "area", c1: c1.col, r1: c1.row, c2: c2.col, r2: c2.row }];
      }
      return [j, { kind: "cell", col: c1.col, row: c1.row }];
    }
    const col = COL.exec(t1);
    const row = ROW.exec(t1);
    if (col || row) {
      const rg = tryRange();
      if (rg) {
        const col2 = COL.exec(rg[1]);
        const row2 = ROW.exec(rg[1]);
        if (col && col2) {
          const a = colNum(col[2]!), b = colNum(col2[2]!);
          if (a <= MAX_COL && b <= MAX_COL) return [rg[0], { kind: "cols", a: { n: a, abs: col[1] === "$" }, b: { n: b, abs: col2[1] === "$" } }];
        }
        if (row && row2) {
          const a = Number(row[2]), b = Number(row2[2]);
          if (a >= 1 && b >= 1 && a <= MAX_ROW && b <= MAX_ROW) return [rg[0], { kind: "rows", a: { n: a, abs: row[1] === "$" }, b: { n: b, abs: row2[1] === "$" } }];
        }
      }
    }
    return null;
  };

  while (i < n) {
    const ch = f[i]!;
    if (ch === '"') {
      i++;
      while (i < n) {
        if (f[i] === '"') {
          if (f[i + 1] === '"') i += 2;
          else break;
        } else i++;
      }
      i++;
      continue;
    }
    if (ch === "#") {
      i++;
      while (i < n && /[A-Za-z0-9/!?]/.test(f[i]!)) i++;
      continue;
    }
    if (ch === "[") {
      const m = /^\[(\d+)\]/.exec(f.slice(i));
      if (m) {
        external = true;
        i += m[0].length;
        while (i < n && f[i] !== "!" && !/[,()+\-*/^&=<> ]/.test(f[i]!)) i++;
        if (f[i] === "!") {
          i++;
          const b = readBody(i);
          i = b ? b[0] : i;
        }
        continue;
      }
      let depth = 0;
      while (i < n) {
        if (f[i] === "[") depth++;
        else if (f[i] === "]" && --depth === 0) {
          i++;
          break;
        }
        i++;
      }
      // [path]Sheet!A1 is another workbook; Table[Col] is a structured reference.
      let k = i;
      while (k < n && IDENT.test(f[k]!)) k++;
      if (k > i && f[k] === "!") {
        external = true;
        const b = readBody(k + 1);
        i = b ? b[0] : k + 1;
      } else structured = true;
      continue;
    }
    if (ch === "'") {
      let j = i + 1;
      while (j < n) {
        if (f[j] === "'") {
          if (f[j + 1] === "'") j += 2;
          else break;
        } else j++;
      }
      const quoted = f.slice(i, j + 1);
      const inner = unquoteSheet(quoted);
      if (f[j + 1] !== "!") {
        i = j + 1;
        continue;
      }
      if (inner.startsWith("[")) {
        external = true;
        const b = readBody(j + 2);
        i = b ? b[0] : j + 2;
        continue;
      }
      const b = readBody(j + 2);
      if (inner.includes(":")) {
        const [s1, s2] = inner.split(":");
        threeD.push([s1!, s2!]);
        i = b ? b[0] : j + 2;
        continue;
      }
      if (b) pieces.push({ start: i, end: b[0], sheet: inner, prefix: quoted + "!", ref: b[1] });
      i = b ? b[0] : j + 2;
      continue;
    }
    if (IDENT.test(ch)) {
      // Not inside an identifier: the previous char is not an identifier char.
      let j = i;
      while (j < n && IDENT.test(f[j]!)) j++;
      const tok = f.slice(i, j);
      if (f[j] === "!") {
        const b = readBody(j + 1);
        if (b) pieces.push({ start: i, end: b[0], sheet: tok, prefix: tok + "!", ref: b[1] });
        i = b ? b[0] : j + 1;
        continue;
      }
      if (f[j] === ":") {
        // Sheet1:Sheet3!A1 (3-D) or a range A1:B2 / A:C / 1:3.
        let k = j + 1;
        while (k < n && IDENT.test(f[k]!)) k++;
        if (f[k] === "!") {
          threeD.push([tok, f.slice(j + 1, k)]);
          const b = readBody(k + 1);
          i = b ? b[0] : k + 1;
          continue;
        }
      }
      const b = readBody(i);
      if (b) {
        pieces.push({ start: i, end: b[0], sheet: null, prefix: "", ref: b[1] });
        i = b[0];
      } else i = j;
      continue;
    }
    i++;
  }
  return { pieces, threeD, external, structured };
}

export interface ShiftContext {
  /** Sheet the formula lives on (null for a defined name: unqualified refs are refused). */
  formulaSheet: string | null;
  /** Worksheet names in workbook order, for 3-D references. */
  sheetOrder: readonly string[];
}

const sameSheet = (a: string, b: string) => a.toUpperCase() === b.toUpperCase();

/** Apply a structural op to every reference in a formula. Returns the new text. */
export function shiftFormula(f: string, op: StructOp, ctx: ShiftContext): string {
  const scan = scanFormula(f);
  for (const [a, b] of scan.threeD) {
    const ia = ctx.sheetOrder.findIndex((s) => sameSheet(s, a));
    const ib = ctx.sheetOrder.findIndex((s) => sameSheet(s, b));
    const io = ctx.sheetOrder.findIndex((s) => sameSheet(s, op.sheet));
    if (ia < 0 || ib < 0 || (io >= Math.min(ia, ib) && io <= Math.max(ia, ib))) throw new CannotMove(`a 3-D reference (${a}:${b}) spans "${op.sheet}"`);
  }
  let out = "";
  let at = 0;
  for (const p of scan.pieces) {
    const target = p.sheet ?? ctx.formulaSheet;
    // A reference whose sheet was deleted (#REF!$A$2, as Excel writes it) names no sheet: it stays.
    if (target === null && /#REF!$/i.test(f.slice(0, p.start))) continue;
    if (target === null) throw new CannotMove("a defined name has a reference without a sheet name");
    if (!sameSheet(target, op.sheet)) continue;
    const moved = moveRef(p.ref, op);
    const text = moved ? p.prefix + fmtRef(moved) : `${p.prefix}#REF!`;
    out += f.slice(at, p.start) + text;
    at = p.end;
  }
  return out + f.slice(at);
}

/** Copy a formula by (dr, dc): relative references move, absolute ones stay. */
export function translateFormula(f: string, dr: number, dc: number): string {
  if (!dr && !dc) return f;
  const scan = scanFormula(f);
  let out = "";
  let at = 0;
  for (const p of scan.pieces) {
    const moved = translateRef(p.ref, dr, dc);
    out += f.slice(at, p.start) + (moved ? p.prefix + fmtRef(moved) : `${p.prefix}#REF!`);
    at = p.end;
  }
  return out + f.slice(at);
}

/** A reference-list attribute (sqref "A1:B2 D4", ref "A1:C9"). null = everything deleted. */
export function shiftRefList(list: string, op: StructOp): string | null {
  const out: string[] = [];
  for (const part of list.trim().split(/\s+/)) {
    if (!part) continue;
    const scan = scanFormula(part);
    const p = scan.pieces[0];
    if (!p || p.start !== 0 || p.end !== part.length || p.sheet) throw new CannotMove(`cannot read the range "${part}"`);
    const moved = moveRef(p.ref, op);
    if (moved) out.push(fmtRef(moved));
  }
  return out.length ? out.join(" ") : null;
}

/** How a sheet name is written before "!": quoted when Excel would quote it. */
export function sheetPrefix(name: string): string {
  const plain = /^[\p{L}_\\][\p{L}\p{N}_.]*$/u.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) && !/^R\d*C\d*$/i.test(name) && !/^(TRUE|FALSE)$/i.test(name);
  return plain ? `${name}!` : `'${name.replace(/'/g, "''")}'!`;
}

/**
 * Rename (newName) or delete (newName === null) a sheet in every reference of a
 * formula. A deleted sheet's references become #REF!A1 as Excel writes them.
 * 3-D references that name the sheet are refused.
 */
export function retargetSheet(f: string, oldName: string, newName: string | null): string {
  const scan = scanFormula(f);
  for (const [a, b] of scan.threeD) if (sameSheet(a, oldName) || sameSheet(b, oldName)) throw new CannotMove(`a 3-D reference (${a}:${b}) names "${oldName}"`);
  let out = "";
  let at = 0;
  for (const p of scan.pieces) {
    if (p.sheet === null || !sameSheet(p.sheet, oldName)) continue;
    out += f.slice(at, p.start) + (newName === null ? "#REF!" : sheetPrefix(newName)) + fmtRef(p.ref);
    at = p.end;
  }
  out += f.slice(at);
  // A reference already broken on that sheet (Sheet1!#REF!, POI 51963) names the sheet too
  // (a18 sweep: the new L12 rule found names left on the old sheet name). Outside string literals.
  return out
    .split(/("(?:[^"]|"")*")/)
    .map((seg, k) => (k % 2 ? seg : seg.replace(/(?<![\w.\]#'])('(?:[^']|'')+'|[A-Za-z_\u00c0-\uffff][\w.\u00c0-\uffff]*)!#REF!/g, (m, sh: string) => {
      const n = sh.startsWith("'") ? sh.slice(1, -1).replace(/''/g, "'") : sh;
      return sameSheet(n, oldName) ? (newName === null ? "#REF!" : sheetPrefix(newName) + "#REF!") : m;
    })))
    .join("");
}

/** True when the formula has any 3-D reference. */
export const hasThreeD = (f: string): boolean => scanFormula(f).threeD.length > 0;
